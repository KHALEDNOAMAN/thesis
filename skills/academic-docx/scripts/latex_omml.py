"""
Trình biên dịch LaTeX sang Word Equation OMML chuẩn ECMA-376 (Cambria Math).

Kiến trúc:
- Tokenizer tách chuỗi LaTeX thành luồng token (lệnh macro, nhóm ngoặc, chỉ số,
  môi trường, khoảng trắng, toán tử) bảo toàn dấu cách trong chế độ văn bản (`\\text`).
- Recursive-Descent Parser dựng trực tiếp cây XML `lxml.etree._Element` bằng cách
  tái sử dụng các hàm nền từ `omml_builder.py` (không sửa đổi `omml_builder.py`).
- Luôn tuân thủ 2 quy tắc an toàn OMML của Microsoft Word:
  1) Mọi nội dung đơn nằm trong cặp ngoặc `<m:d>` (`m_delim`) phải được bọc 2 lớp
     `[inner_items]` để tạo duy nhất 1 thẻ `<m:e>`, tránh Word tự chèn dấu `|`.
  2) Không bao giờ sinh thẻ `<m:e>` rỗng trong `<m:sSup>`, `<m:sSub>`, `<m:sSubSup>`,
     `<m:rad>`, `<m:acc>`, `<m:bar>`, `<m:nary>`, `<m:limLow>`, `<m:limUpp>`.
"""
from __future__ import annotations

import logging
import os
import re
import sys
from dataclasses import dataclass
from typing import Any

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from omml_builder import (  # noqa: E402
    M,
    W,
    _append_children,
    _m,
    _wrap_e,
    add_math_para,
    m_aug,
    m_b,
    m_cases,
    m_delim,
    m_frac,
    m_grid,
    m_mat,
    m_omath,
    m_omath_para,
    m_r,
    m_rad,
    m_sfrac,
    m_sub,
    m_subsup,
    m_sup,
    m_t,
    m_v,
    prevent_table_row_splits,
    set_rfonts_all,
    set_table_borderless,
)

LOGGER = logging.getLogger(__name__)

# Ký tự khoảng trắng mảnh (thin space) dùng làm phần tử đệm an toàn khi biểu thức
# đầu vào thiếu toán hạng (tránh sinh <m:e/> rỗng làm Word báo lỗi ô vuông nét đứt).
_SAFE_PLACEHOLDER = "\u2009"

# ---------------------------------------------------------------------------
# Bảng ánh xạ ký hiệu LaTeX -> Unicode chuẩn ISO 80000-2 & Cambria Math
# ---------------------------------------------------------------------------

# Chữ Hy Lạp thường: in nghiêng theo ISO 80000-2 (m_v)
GREEK_LOWER: dict[str, str] = {
    "alpha": "\u03B1",
    "beta": "\u03B2",
    "gamma": "\u03B3",
    "delta": "\u03B4",
    "epsilon": "\u03F5",
    "varepsilon": "\u03B5",
    "zeta": "\u03B6",
    "eta": "\u03B7",
    "theta": "\u03B8",
    "vartheta": "\u03D1",
    "iota": "\u03B9",
    "kappa": "\u03BA",
    "varkappa": "\u03F0",
    "lambda": "\u03BB",
    "mu": "\u03BC",
    "nu": "\u03BD",
    "xi": "\u03BE",
    "omicron": "\u03BF",
    "pi": "\u03C0",
    "varpi": "\u03D6",
    "rho": "\u03C1",
    "varrho": "\u03F1",
    "sigma": "\u03C3",
    "varsigma": "\u03C2",
    "tau": "\u03C4",
    "upsilon": "\u03C5",
    "phi": "\u03D5",
    "varphi": "\u03C6",
    "chi": "\u03C7",
    "psi": "\u03C8",
    "omega": "\u03C9",
    "ell": "\u2113",
}

# Chữ Hy Lạp hoa: in đứng theo ISO 80000-2 (m_t)
GREEK_UPPER: dict[str, str] = {
    "Gamma": "\u0393",
    "Delta": "\u0394",
    "Theta": "\u0398",
    "Lambda": "\u039B",
    "Xi": "\u039E",
    "Pi": "\u03A0",
    "Sigma": "\u03A3",
    "Upsilon": "\u03A5",
    "Phi": "\u03A6",
    "Psi": "\u03A8",
    "Omega": "\u03A9",
}

# Quan hệ, mũi tên, toán tử hai ngôi, ký hiệu logic & hình học (in đứng)
SYMBOLS_UPRIGHT: dict[str, str] = {
    # Quan hệ so sánh & tương đương
    "le": "\u2264",
    "leq": "\u2264",
    "leqslant": "\u2264",
    "ge": "\u2265",
    "geq": "\u2265",
    "geqslant": "\u2265",
    "neq": "\u2260",
    "ne": "\u2260",
    "approx": "\u2248",
    "equiv": "\u2261",
    "sim": "\u223C",
    "simeq": "\u2243",
    "cong": "\u2245",
    "propto": "\u221D",
    "ll": "\u226A",
    "gg": "\u226B",
    "prec": "\u227A",
    "succ": "\u227B",
    "preceq": "\u2AAF",
    "succeq": "\u2AB0",
    "asymp": "\u224D",
    "doteq": "\u2250",
    # Toán tử số học & đại số
    "pm": "\u00B1",
    "mp": "\u2213",
    "times": "\u00D7",
    "cdot": "\u00B7",
    "div": "\u00F7",
    "ast": "\u2217",
    "star": "\u22C6",
    "circ": "\u2218",
    "bullet": "\u2219",
    "oplus": "\u2295",
    "otimes": "\u2297",
    "odot": "\u2299",
    "ominus": "\u2296",
    "setminus": "\u2216",
    # Giải tích & vô cực
    "partial": "\u2202",
    "nabla": "\u2207",
    "infty": "\u221E",
    "aleph": "\u2135",
    "hbar": "\u210F",
    "Re": "\u211C",
    "Im": "\u2111",
    "wp": "\u2118",
    "prime": "\u2032",
    "dagger": "\u2020",
    "ddagger": "\u2021",
    # Tập hợp & logic
    "in": "\u2208",
    "notin": "\u2209",
    "ni": "\u220B",
    "subset": "\u2282",
    "subseteq": "\u2286",
    "supset": "\u2283",
    "supseteq": "\u2287",
    "nsubseteq": "\u2288",
    "subsetneq": "\u228A",
    "cup": "\u222A",
    "cap": "\u2229",
    "emptyset": "\u2205",
    "varnothing": "\u2205",
    "forall": "\u2200",
    "exists": "\u2203",
    "nexists": "\u2204",
    "neg": "\u00AC",
    "lnot": "\u00AC",
    "land": "\u2227",
    "wedge": "\u2227",
    "lor": "\u2228",
    "vee": "\u2228",
    "top": "\u22A4",
    "bot": "\u22A5",
    "vdash": "\u22A2",
    "models": "\u22A8",
    "therefore": "\u2234",
    "because": "\u2235",
    # Mũi tên
    "to": "\u2192",
    "rightarrow": "\u2192",
    "leftarrow": "\u2190",
    "gets": "\u2190",
    "leftrightarrow": "\u2194",
    "Rightarrow": "\u21D2",
    "implies": "\u21D2",
    "Leftarrow": "\u21D0",
    "impliedby": "\u21D0",
    "Leftrightarrow": "\u21D4",
    "iff": "\u21D4",
    "mapsto": "\u21A6",
    "longmapsto": "\u27FC",
    "longrightarrow": "\u27F6",
    "longleftarrow": "\u27F5",
    "longleftrightarrow": "\u27F7",
    "Longrightarrow": "\u27F9",
    "Longleftarrow": "\u27F8",
    "Longleftrightarrow": "\u27FA",
    "uparrow": "\u2191",
    "downarrow": "\u2193",
    "updownarrow": "\u2195",
    "nearrow": "\u2197",
    "searrow": "\u2198",
    "swarrow": "\u2199",
    "nwarrow": "\u2196",
    # Hình học
    "perp": "\u22A5",
    "parallel": "\u2225",
    "angle": "\u2220",
    "measuredangle": "\u2221",
    "triangle": "\u25B3",
    "bigtriangleup": "\u25B3",
    "square": "\u25A1",
    "Box": "\u25A1",
    "degree": "\u00B0",
    # Dấu chấm lửng
    "dots": "\u2026",
    "ldots": "\u2026",
    "cdots": "\u22EF",
    "vdots": "\u22EE",
    "ddots": "\u22F1",
    # Ký tự thoát & dấu ngoặc đơn lẻ
    "{": "{",
    "}": "}",
    "%": "%",
    "$": "$",
    "&": "&",
    "_": "_",
    "#": "#",
    "|": "\u2016",
    "Vert": "\u2016",
    "vert": "|",
    "mid": "|",
    "backslash": "\\",
    "langle": "\u27E8",
    "rangle": "\u27E9",
    "lfloor": "\u230A",
    "rfloor": "\u230B",
    "lceil": "\u2308",
    "rceil": "\u2309",
}

# Lệnh khoảng trắng toán học trong LaTeX
SPACING_COMMANDS: dict[str, str] = {
    ",": "\u2009",
    ":": "\u205F",
    ">": "\u205F",
    ";": "\u2005",
    " ": " ",
    "quad": "\u2001",
    "qquad": "\u2001\u2001",
    "!": "",
    "enspace": "\u2002",
    "thinspace": "\u2009",
}

# Toán tử lớn (<m:nary>): (ký tự Unicode, vị trí giới hạn mặc định)
NARY_OPERATORS: dict[str, tuple[str, str]] = {
    "sum": ("\u2211", "undOvr"),
    "prod": ("\u220F", "undOvr"),
    "coprod": ("\u2210", "undOvr"),
    "int": ("\u222B", "subSup"),
    "iint": ("\u222C", "subSup"),
    "iiint": ("\u222D", "subSup"),
    "oint": ("\u222E", "subSup"),
    "bigcup": ("\u22C3", "undOvr"),
    "bigcap": ("\u22C2", "undOvr"),
    "bigoplus": ("\u2A01", "undOvr"),
    "bigotimes": ("\u2A02", "undOvr"),
    "bigvee": ("\u22C1", "undOvr"),
    "bigwedge": ("\u22C0", "undOvr"),
    "bigsqcup": ("\u2A06", "undOvr"),
}

# Toán tử giới hạn đặt dưới (<m:limLow>) khi có chỉ số `_`
LIMIT_OPERATORS: dict[str, str] = {
    "lim": "lim",
    "limsup": "lim sup",
    "liminf": "lim inf",
    "max": "max",
    "min": "min",
    "sup": "sup",
    "inf": "inf",
    "argmax": "arg max",
    "argmin": "arg min",
}

# Toán tử hàm chuẩn ISO 80000-2: bắt buộc dựng thẳng (<m:nor/>)
UPRIGHT_OPERATORS: dict[str, str] = {
    "sin": "sin",
    "cos": "cos",
    "tan": "tan",
    "cot": "cot",
    "sec": "sec",
    "csc": "csc",
    "arcsin": "arcsin",
    "arccos": "arccos",
    "arctan": "arctan",
    "sinh": "sinh",
    "cosh": "cosh",
    "tanh": "tanh",
    "coth": "coth",
    "ln": "ln",
    "log": "log",
    "exp": "exp",
    "det": "det",
    "rank": "rank",
    "dim": "dim",
    "ker": "ker",
    "tr": "tr",
    "arg": "arg",
    "gcd": "gcd",
    "lcm": "lcm",
    "deg": "deg",
    "hom": "hom",
    "Pr": "Pr",
    "mod": "mod",
    "bmod": "mod",
    "sgn": "sgn",
    "diag": "diag",
    "span": "span",
    "Var": "Var",
    "Cov": "Cov",
    "Corr": "Corr",
}

# Dấu mũ & vector dùng <m:acc>
ACCENT_COMMANDS: dict[str, str] = {
    "hat": "\u0302",
    "widehat": "\u0302",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "vec": "\u20D7",
    "overrightarrow": "\u20D7",
    "bar": "\u0304",
    "dot": "\u0307",
    "ddot": "\u0308",
    "check": "\u030C",
    "breve": "\u0306",
    "acute": "\u0301",
    "grave": "\u0300",
}

# Ký hiệu tập số Blackboard Bold (\mathbb{...})
_BLACKBOARD_SPECIAL: dict[str, str] = {
    "C": "\u2102",
    "H": "\u210D",
    "N": "\u2115",
    "P": "\u2119",
    "Q": "\u211A",
    "R": "\u211D",
    "Z": "\u2124",
}

_SCRIPT_SPECIAL: dict[str, str] = {
    "B": "\u212C",
    "E": "\u2130",
    "F": "\u2131",
    "H": "\u210B",
    "I": "\u2110",
    "L": "\u2112",
    "M": "\u2133",
    "R": "\u211B",
}

# Lệnh chỉnh cỡ ngoặc không tạo nhóm cấu trúc riêng (bỏ qua tiền tố)
_SIZING_PREFIXES = {
    "big",
    "Big",
    "bigg",
    "Bigg",
    "bigl",
    "bigr",
    "Bigl",
    "Bigr",
    "biggl",
    "biggr",
    "Biggl",
    "Biggr",
    "bigm",
    "Bigm",
    "displaystyle",
    "textstyle",
    "scriptstyle",
    "scriptscriptstyle",
    "limits",
    "nolimits",
}

# Các ký tự/toán tử kết thúc phần thân (operand) của <m:nary> ở cùng cấp ngoặc
_NARY_BOUNDARY_CHARS = {"=", "+", "-", "<", ">", ",", ";", ":"}
_NARY_BOUNDARY_CMDS = {
    "le",
    "leq",
    "leqslant",
    "ge",
    "geq",
    "geqslant",
    "neq",
    "ne",
    "approx",
    "equiv",
    "sim",
    "simeq",
    "cong",
    "pm",
    "mp",
    "to",
    "rightarrow",
    "leftarrow",
    "Rightarrow",
    "implies",
    "Leftrightarrow",
    "iff",
    "mapsto",
    "in",
    "notin",
    "subset",
    "subseteq",
}

# Ánh xạ ký tự ngoặc co giãn cho \left / \right / \middle
_DELIM_CHAR_MAP: dict[str, str] = {
    "(": "(",
    ")": ")",
    "[": "[",
    "]": "]",
    "|": "|",
    "/": "/",
    ".": "",
    "{": "{",
    "}": "}",
    "Vert": "\u2016",
    "vert": "|",
    "langle": "\u27E8",
    "rangle": "\u27E9",
    "lfloor": "\u230A",
    "rfloor": "\u230B",
    "lceil": "\u2308",
    "rceil": "\u2309",
    "backslash": "\\",
}

# Ánh xạ môi trường ma trận -> (beg, end)
_MATRIX_ENV_DELIMS: dict[str, tuple[str | None, str | None]] = {
    "pmatrix": ("(", ")"),
    "bmatrix": ("[", "]"),
    "vmatrix": ("|", "|"),
    "Vmatrix": ("\u2016", "\u2016"),
    "Bmatrix": ("{", "}"),
    "matrix": (None, None),
    "smallmatrix": (None, None),
}


def _to_blackboard_bold(text: str) -> str:
    """Chuyển chữ cái/chữ số sang ký tự Unicode Mathematical Double-Struck (ℝ, ℕ, ℤ, ℚ, ℂ...)."""
    out: list[str] = []
    for ch in text:
        if ch in _BLACKBOARD_SPECIAL:
            out.append(_BLACKBOARD_SPECIAL[ch])
        elif "A" <= ch <= "Z":
            out.append(chr(0x1D538 + (ord(ch) - ord("A"))))
        elif "a" <= ch <= "z":
            out.append(chr(0x1D552 + (ord(ch) - ord("a"))))
        elif "0" <= ch <= "9":
            out.append(chr(0x1D7D8 + (ord(ch) - ord("0"))))
        else:
            out.append(ch)
    return "".join(out)


def _to_math_script(text: str) -> str:
    """Chuyển chữ hoa sang ký tự Unicode Mathematical Script (ℒ, 𝒪, 𝒩...)."""
    out: list[str] = []
    for ch in text:
        if ch in _SCRIPT_SPECIAL:
            out.append(_SCRIPT_SPECIAL[ch])
        elif "A" <= ch <= "Z":
            out.append(chr(0x1D49C + (ord(ch) - ord("A"))))
        else:
            out.append(ch)
    return "".join(out)


# ---------------------------------------------------------------------------
# Hàm dựng các phần tử OMML chuyên biệt chưa có sẵn trong omml_builder.py
# ---------------------------------------------------------------------------


def _ensure_non_empty(items: list[etree._Element] | etree._Element | None, size_pt: float) -> list[etree._Element]:
    """Đảm bảo danh sách phần tử OMML không bao giờ rỗng trước khi đưa vào thẻ <m:e>."""
    if items is None:
        return [m_t(_SAFE_PLACEHOLDER, size_pt=size_pt)]
    if isinstance(items, etree._Element):
        return [items]
    filtered = [it for it in items if it is not None]
    return filtered if filtered else [m_t(_SAFE_PLACEHOLDER, size_pt=size_pt)]


def _m_rad_with_deg(radicand: list[etree._Element], degree: list[etree._Element], size_pt: float) -> etree._Element:
    """Tạo căn bậc n `<m:rad>` với `<m:degHide m:val="0"/>` và `<m:deg>` chứa bậc căn."""
    el = _m("rad")
    radPr = _m("radPr")
    radPr.append(_m("degHide", val="0"))
    el.append(radPr)
    deg_el = _m("deg")
    _append_children(deg_el, _ensure_non_empty(degree, size_pt=max(8.0, size_pt - 2)), size_pt=size_pt)
    el.append(deg_el)
    el.append(_wrap_e(_ensure_non_empty(radicand, size_pt=size_pt), size_pt=size_pt))
    return el


def _m_acc(body: list[etree._Element], chr_val: str, size_pt: float) -> etree._Element:
    """Tạo dấu mũ/vector `<m:acc>` (ví dụ `\\hat`, `\\vec`, `\\tilde`, `\\dot`, `\\ddot`)."""
    el = _m("acc")
    accPr = _m("accPr")
    accPr.append(_m("chr", val=chr_val))
    el.append(accPr)
    el.append(_wrap_e(_ensure_non_empty(body, size_pt=size_pt), size_pt=size_pt))
    return el


def _m_bar(body: list[etree._Element], pos: str, size_pt: float) -> etree._Element:
    """Tạo gạch ngang trên/dưới `<m:bar>` cho `\\overline` (`top`) và `\\underline` (`bot`)."""
    el = _m("bar")
    barPr = _m("barPr")
    barPr.append(_m("pos", val=pos))
    el.append(barPr)
    el.append(_wrap_e(_ensure_non_empty(body, size_pt=size_pt), size_pt=size_pt))
    return el


def _m_nary(
    chr_val: str,
    sub_items: list[etree._Element] | None,
    sup_items: list[etree._Element] | None,
    body_items: list[etree._Element],
    lim_loc: str,
    size_pt: float,
) -> etree._Element:
    """Tạo toán tử n-ngôi `<m:nary>` (tổng, tích, tích phân, hợp, giao) chuẩn ECMA-376."""
    el = _m("nary")
    naryPr = _m("naryPr")
    naryPr.append(_m("chr", val=chr_val))
    naryPr.append(_m("limLoc", val=lim_loc))
    naryPr.append(_m("grow", val="1"))
    has_sub = bool(sub_items)
    has_sup = bool(sup_items)
    naryPr.append(_m("subHide", val="0" if has_sub else "1"))
    naryPr.append(_m("supHide", val="0" if has_sup else "1"))
    el.append(naryPr)

    sub_el = _m("sub")
    if has_sub:
        _append_children(sub_el, sub_items, size_pt=size_pt)
    el.append(sub_el)

    sup_el = _m("sup")
    if has_sup:
        _append_children(sup_el, sup_items, size_pt=size_pt)
    el.append(sup_el)

    el.append(_wrap_e(_ensure_non_empty(body_items, size_pt=size_pt), size_pt=size_pt))
    return el


def _m_lim_low(base: list[etree._Element], lim_items: list[etree._Element], size_pt: float) -> etree._Element:
    """Tạo toán tử có giới hạn nằm dưới `<m:limLow>` (như `\\lim_{x \\to 0}`)."""
    el = _m("limLow")
    el.append(_m("limLowPr"))
    el.append(_wrap_e(_ensure_non_empty(base, size_pt=size_pt), size_pt=size_pt))
    lim_el = _m("lim")
    _append_children(lim_el, _ensure_non_empty(lim_items, size_pt=size_pt), size_pt=size_pt)
    el.append(lim_el)
    return el


def _m_lim_upp(base: list[etree._Element], lim_items: list[etree._Element], size_pt: float) -> etree._Element:
    """Tạo toán tử có giới hạn nằm trên `<m:limUpp>`."""
    el = _m("limUpp")
    el.append(_m("limUppPr"))
    el.append(_wrap_e(_ensure_non_empty(base, size_pt=size_pt), size_pt=size_pt))
    lim_el = _m("lim")
    _append_children(lim_el, _ensure_non_empty(lim_items, size_pt=size_pt), size_pt=size_pt)
    el.append(lim_el)
    return el


# ---------------------------------------------------------------------------
# Tokenizer
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Token:
    kind: str  # CMD, LBRACE, RBRACE, LBRACK, RBRACK, SUB, SUP, AMP, NEWLINE, WS, NUMBER, CHAR
    value: str
    pos: int


def tokenize_latex(src: str) -> list[Token]:
    """Tách chuỗi LaTeX thành danh sách token có vị trí nguồn để phân tích đệ quy."""
    tokens: list[Token] = []
    n = len(src)
    i = 0
    while i < n:
        ch = src[i]

        # Bỏ qua chú thích LaTeX (từ % chưa thoát tới hết dòng)
        if ch == "%":
            nl = src.find("\n", i)
            i = n if nl == -1 else nl + 1
            continue

        # Khoảng trắng (giữ lại token WS để chế độ \text{...} bảo toàn đúng dấu cách)
        if ch.isspace():
            start = i
            while i < n and src[i].isspace():
                i += 1
            tokens.append(Token("WS", src[start:i], start))
            continue

        # Lệnh bắt đầu bằng dấu gạch chéo ngược
        if ch == "\\":
            start = i
            if i + 1 >= n:
                tokens.append(Token("CHAR", "\\", start))
                i += 1
                continue
            nxt = src[i + 1]
            if nxt == "\\":
                tokens.append(Token("NEWLINE", "\\\\", start))
                i += 2
            elif nxt.isalpha():
                j = i + 1
                while j < n and src[j].isalpha():
                    j += 1
                tokens.append(Token("CMD", src[i + 1 : j], start))
                i = j
            else:
                tokens.append(Token("CMD", nxt, start))
                i += 2
            continue

        if ch == "{":
            tokens.append(Token("LBRACE", ch, i))
            i += 1
        elif ch == "}":
            tokens.append(Token("RBRACE", ch, i))
            i += 1
        elif ch == "[":
            tokens.append(Token("LBRACK", ch, i))
            i += 1
        elif ch == "]":
            tokens.append(Token("RBRACK", ch, i))
            i += 1
        elif ch == "_":
            tokens.append(Token("SUB", ch, i))
            i += 1
        elif ch == "^":
            tokens.append(Token("SUP", ch, i))
            i += 1
        elif ch == "&":
            tokens.append(Token("AMP", ch, i))
            i += 1
        elif ch.isdigit():
            start = i
            while i < n and src[i].isdigit():
                i += 1
            # Gom phần thập phân nếu dấu chấm theo sau bởi chữ số (vd: 3.14)
            if i + 1 < n and src[i] == "." and src[i + 1].isdigit():
                i += 1
                while i < n and src[i].isdigit():
                    i += 1
            tokens.append(Token("NUMBER", src[start:i], start))
            continue
        else:
            tokens.append(Token("CHAR", ch, i))
            i += 1

    return tokens


# ---------------------------------------------------------------------------
# Recursive-Descent Parser: LaTeX -> danh sách phần tử OMML
# ---------------------------------------------------------------------------


class _LatexOmmlParser:
    """Bộ phân tích đệ quy chuyển luồng token LaTeX thành danh sách nút XML OMML."""

    def __init__(self, tokens: list[Token], size_pt: float = 12.0, display: bool = False):
        self.tokens = tokens
        self.pos = 0
        self.size_pt = float(size_pt)
        self.display = bool(display)
        self.warnings: list[str] = []
        # Ghi nhận các nút sinh ra từ \begin{array}{...|...} để tránh bọc ngoặc đôi trong \left...\right
        self._augmented_array_nodes: set[int] = set()

    def _warn(self, msg: str) -> None:
        self.warnings.append(msg)
        LOGGER.warning("latex_omml: %s", msg)

    def _skip_ws(self) -> None:
        while self.pos < len(self.tokens) and self.tokens[self.pos].kind == "WS":
            self.pos += 1

    def _peek(self, skip_ws: bool = True) -> Token | None:
        idx = self.pos
        if skip_ws:
            while idx < len(self.tokens) and self.tokens[idx].kind == "WS":
                idx += 1
        return self.tokens[idx] if idx < len(self.tokens) else None

    def _next(self, skip_ws: bool = True) -> Token | None:
        if skip_ws:
            self._skip_ws()
        if self.pos >= len(self.tokens):
            return None
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def parse_all(self) -> list[etree._Element]:
        """Phân tích toàn bộ luồng token tới cuối chuỗi."""
        return self._parse_sequence(stop_kinds=set(), stop_cmds=set())

    def _parse_sequence(
        self,
        stop_kinds: set[str],
        stop_cmds: set[str],
        style_override: str | None = None,
    ) -> list[etree._Element]:
        """Phân tích một dãy biểu thức cho tới khi gặp token dừng mong muốn."""
        nodes: list[etree._Element] = []
        while True:
            tok = self._peek(skip_ws=True)
            if tok is None:
                break
            if tok.kind in stop_kinds:
                break
            if tok.kind == "CMD" and tok.value in stop_cmds:
                break

            # Bắt dấu ngoặc đóng thừa ở cấp trên cùng mà không làm crash trình phân tích
            if tok.kind == "RBRACE":
                self._warn(f"Dấu '}}' thừa tại vị trí {tok.pos}")
                self._next(skip_ws=True)
                continue

            item_nodes = self._parse_term(style_override=style_override)
            nodes.extend(item_nodes)
        return nodes

    def _parse_term(self, style_override: str | None = None) -> list[etree._Element]:
        """Phân tích một hạng tử có thể kèm theo mũ/chỉ số hậu tố (`_`, `^`, `'`)."""
        tok = self._peek(skip_ws=True)
        if tok is None:
            return []

        # Xử lý các toán tử lớn <m:nary> có cú pháp riêng (cận dưới/trên + thân toán tử)
        if tok.kind == "CMD" and tok.value in NARY_OPERATORS:
            return [self._parse_nary()]

        # Xử lý toán tử giới hạn đặt dưới <m:limLow> (\lim, \max, \min, \sup, \inf...)
        if tok.kind == "CMD" and tok.value in LIMIT_OPERATORS:
            return [self._parse_limit_operator()]

        # Xử lý tiền tố cô lập `_` hoặc `^` không có cơ số phía trước (bẫy <m:e/> rỗng!)
        if tok.kind in ("SUB", "SUP"):
            return self._parse_orphan_script(style_override=style_override)

        # Toán tử nhị phân / dấu câu đơn lẻ không làm cơ số cho chỉ số/mũ mồ côi (vd: `a + ^2`)
        if tok.kind == "CHAR" and tok.value in ("+", "-", "=", ",", ";", ":", "<", ">"):
            return self._parse_atom(style_override=style_override)

        atom_nodes = self._parse_atom(style_override=style_override)
        if not atom_nodes:
            return []

        # Gom các dấu phẩy đạo hàm liên tiếp (', '', ''') và chỉ số `_` / mũ `^`
        return self._attach_postfix_scripts(atom_nodes, style_override=style_override)

    def _parse_orphan_script(self, style_override: str | None = None) -> list[etree._Element]:
        """Phòng lỗi <m:e/> rỗng khi `_` hoặc `^` xuất hiện không có cơ số đi trước."""
        tok = self._next(skip_ws=True)
        assert tok is not None
        arg = self._parse_required_arg(style_override=style_override)
        # Trường hợp phổ biến `^\circ` đứng riêng -> xuất thẳng ký hiệu độ °
        if tok.kind == "SUP" and len(arg) == 1:
            t_el = arg[0].find(f"{M}t")
            if t_el is not None and t_el.text == "\u2218":
                return [m_t("\u00B0", size_pt=self.size_pt)]
        self._warn(f"Chỉ số/mũ '{tok.value}' thiếu cơ số tại vị trí {tok.pos}; chèn đệm an toàn")
        base = [m_t(_SAFE_PLACEHOLDER, size_pt=self.size_pt)]
        if tok.kind == "SUB":
            return [m_sub(base, _ensure_non_empty(arg, self.size_pt), size_pt=self.size_pt)]
        return [m_sup(base, _ensure_non_empty(arg, self.size_pt), size_pt=self.size_pt)]

    def _attach_postfix_scripts(
        self,
        base_nodes: list[etree._Element],
        style_override: str | None = None,
    ) -> list[etree._Element]:
        """Gắn các hậu tố dấu phẩy đạo hàm (`'`) và chỉ số dưới/trên (`_`, `^`) vào cơ số."""
        if not base_nodes:
            return []

        # Nếu cơ số gồm nhiều nút (ví dụ nhóm ngoặc), chỉ gắn script vào toàn bộ nhóm hoặc nút cuối
        prefix = base_nodes[:-1] if len(base_nodes) > 1 else []
        current: list[etree._Element] = [base_nodes[-1]] if prefix else list(base_nodes)

        while True:
            sub_items: list[etree._Element] | None = None
            sup_items: list[etree._Element] | None = None
            primes = 0

            # Đọc mọi kết hợp `'` / `_` / `^` theo bất kỳ thứ tự nào (vd: x_{i,j}^{(k)}, f'_i, y''^2)
            while True:
                nxt = self._peek(skip_ws=True)
                if nxt is None:
                    break
                if nxt.kind == "CHAR" and nxt.value == "'":
                    self._next(skip_ws=True)
                    primes += 1
                elif nxt.kind == "SUB" and sub_items is None:
                    self._next(skip_ws=True)
                    sub_items = self._parse_required_arg(style_override=style_override)
                elif nxt.kind == "SUP" and sup_items is None:
                    self._next(skip_ws=True)
                    sup_items = self._parse_required_arg(style_override=style_override)
                else:
                    break

            if primes == 0 and sub_items is None and sup_items is None:
                break

            if primes > 0:
                prime_map = {1: "\u2032", 2: "\u2033", 3: "\u2034"}
                prime_str = prime_map.get(primes, "\u2032" * primes)
                prime_node = m_t(prime_str, size_pt=self.size_pt)
                if sup_items is None:
                    sup_items = [prime_node]
                else:
                    sup_items = [prime_node] + sup_items

            safe_base = _ensure_non_empty(current, self.size_pt)
            if sub_items is not None and sup_items is not None:
                current = [
                    m_subsup(
                        safe_base,
                        _ensure_non_empty(sub_items, self.size_pt),
                        _ensure_non_empty(sup_items, self.size_pt),
                        size_pt=self.size_pt,
                    )
                ]
            elif sub_items is not None:
                current = [
                    m_sub(
                        safe_base,
                        _ensure_non_empty(sub_items, self.size_pt),
                        size_pt=self.size_pt,
                    )
                ]
            elif sup_items is not None:
                current = [
                    m_sup(
                        safe_base,
                        _ensure_non_empty(sup_items, self.size_pt),
                        size_pt=self.size_pt,
                    )
                ]

        return prefix + current

    def _parse_nary(self) -> etree._Element:
        """Phân tích toán tử lớn `\\sum`, `\\prod`, `\\int`, `\\iint`, `\\oint`, `\\bigcup`, `\\bigcap`."""
        cmd_tok = self._next(skip_ws=True)
        assert cmd_tok is not None
        chr_val, default_lim_loc = NARY_OPERATORS[cmd_tok.value]
        lim_loc = default_lim_loc if self.display else "subSup"

        # Cho phép \limits hoặc \nolimits ghi đè vị trí cận ngay sau toán tử
        nxt = self._peek(skip_ws=True)
        if nxt is not None and nxt.kind == "CMD" and nxt.value in ("limits", "nolimits"):
            self._next(skip_ws=True)
            lim_loc = "undOvr" if nxt.value == "limits" else "subSup"

        sub_items: list[etree._Element] | None = None
        sup_items: list[etree._Element] | None = None
        for _ in range(2):
            p = self._peek(skip_ws=True)
            if p is None:
                break
            if p.kind == "SUB" and sub_items is None:
                self._next(skip_ws=True)
                sub_items = self._parse_required_arg()
            elif p.kind == "SUP" and sup_items is None:
                self._next(skip_ws=True)
                sup_items = self._parse_required_arg()
            else:
                break

        # Thu nhận thân toán hạng (dãy nhân tử liền kề cho tới ranh giới cộng/trừ/quan hệ/kết thúc)
        body_items = self._parse_nary_operand()
        return _m_nary(
            chr_val=chr_val,
            sub_items=sub_items,
            sup_items=sup_items,
            body_items=body_items,
            lim_loc=lim_loc,
            size_pt=self.size_pt,
        )

    def _parse_nary_operand(self) -> list[etree._Element]:
        """Thu nhận các nhân tử thuộc phạm vi `<m:e>` của một toán tử `<m:nary>`."""
        body: list[etree._Element] = []
        stop_kinds = {"RBRACE", "AMP", "NEWLINE"}
        stop_cmds = {"right", "middle", "end", "cr"}
        while True:
            tok = self._peek(skip_ws=True)
            if tok is None or tok.kind in stop_kinds:
                break
            if tok.kind == "CMD" and tok.value in stop_cmds:
                break
            # Dừng tại ranh giới quan hệ hoặc cộng/trừ ở cấp ngoài cùng (chỉ sau khi đã có ít nhất 1 nhân tử
            # hoặc gặp dấu quan hệ ngay lập tức)
            if tok.kind == "CHAR" and tok.value in _NARY_BOUNDARY_CHARS:
                if body or tok.value not in ("+", "-"):
                    break
            if tok.kind == "CMD" and tok.value in _NARY_BOUNDARY_CMDS:
                break
            if tok.kind == "CHAR" and tok.value in (")", "]"):
                break
            term = self._parse_term()
            if not term:
                break
            body.extend(term)
        return body

    def _parse_limit_operator(self) -> etree._Element:
        """Phân tích `\\lim`, `\\max`, `\\min`, `\\sup`, `\\inf` và đặt chỉ số vào `<m:limLow>`."""
        cmd_tok = self._next(skip_ws=True)
        assert cmd_tok is not None
        op_text = LIMIT_OPERATORS[cmd_tok.value]
        base_node = m_t(op_text, size_pt=self.size_pt)

        # Bỏ qua \limits / \nolimits nếu đi kèm
        nxt = self._peek(skip_ws=True)
        if nxt is not None and nxt.kind == "CMD" and nxt.value in ("limits", "nolimits"):
            self._next(skip_ws=True)

        sub_items: list[etree._Element] | None = None
        sup_items: list[etree._Element] | None = None
        for _ in range(2):
            p = self._peek(skip_ws=True)
            if p is None:
                break
            if p.kind == "SUB" and sub_items is None:
                self._next(skip_ws=True)
                sub_items = self._parse_required_arg()
            elif p.kind == "SUP" and sup_items is None:
                self._next(skip_ws=True)
                sup_items = self._parse_required_arg()
            else:
                break

        result: etree._Element = base_node
        if sub_items is not None:
            result = _m_lim_low([result], sub_items, size_pt=self.size_pt)
        if sup_items is not None:
            result = _m_lim_upp([result], sup_items, size_pt=self.size_pt)
        return result

    def _parse_atom(self, style_override: str | None = None) -> list[etree._Element]:
        """Phân tích một nguyên tử ngữ pháp (nhóm ngoặc, macro lệnh, số, chữ cái hoặc ký hiệu)."""
        tok = self._next(skip_ws=True)
        if tok is None:
            return []

        if tok.kind == "LBRACE":
            inner = self._parse_sequence(stop_kinds={"RBRACE"}, stop_cmds=set(), style_override=style_override)
            end_tok = self._peek(skip_ws=True)
            if end_tok is not None and end_tok.kind == "RBRACE":
                self._next(skip_ws=True)
            else:
                self._warn(f"Thiếu dấu '}}' đóng nhóm mở tại vị trí {tok.pos}")
            return inner

        if tok.kind == "NUMBER":
            return [self._styled_run(tok.value, is_variable=False, style_override=style_override)]

        if tok.kind == "LBRACK":
            return [m_t("[", size_pt=self.size_pt)]
        if tok.kind == "RBRACK":
            return [m_t("]", size_pt=self.size_pt)]

        if tok.kind == "CHAR":
            ch = tok.value
            if ch == "-":
                # Chuẩn hóa dấu gạch nối ASCII thành dấu trừ toán học chuẩn U+2212
                return [m_t("\u2212", size_pt=self.size_pt)]
            if ch.isalpha():
                return [self._styled_run(ch, is_variable=True, style_override=style_override)]
            return [self._styled_run(ch, is_variable=False, style_override=style_override)]

        if tok.kind == "CMD":
            return self._parse_command(tok, style_override=style_override)

        # Các token đặc biệt (&, \\) rơi ngoài môi trường -> xuất an toàn thay vì crash
        self._warn(f"Token '{tok.value}' ngoài môi trường bảng/ma trận tại vị trí {tok.pos}")
        return [m_t(tok.value, size_pt=self.size_pt)]

    def _styled_run(self, text: str, is_variable: bool, style_override: str | None = None) -> etree._Element:
        """Tạo `<m:r>` tôn trọng style hiện hành (`p`, `b`, `bi`, `i`) và chuẩn ISO 80000-2."""
        if style_override == "p":
            return m_t(text, size_pt=self.size_pt)
        if style_override == "b":
            return m_b(text, size_pt=self.size_pt)
        if style_override == "bi":
            return m_r(text, style="bi", size_pt=self.size_pt, nor=False)
        if style_override == "i":
            return m_v(text, size_pt=self.size_pt)
        return m_v(text, size_pt=self.size_pt) if is_variable else m_t(text, size_pt=self.size_pt)

    def _parse_command(self, tok: Token, style_override: str | None = None) -> list[etree._Element]:
        """Biên dịch một lệnh macro LaTeX sang phần tử OMML tương ứng."""
        cmd = tok.value

        # 1. Phân số: \frac, \dfrac, \tfrac, \sfrac, \binom
        if cmd in ("frac", "dfrac", "tfrac", "sfrac", "binom"):
            num = self._parse_required_arg(style_override=style_override)
            den = self._parse_required_arg(style_override=style_override)
            safe_num = _ensure_non_empty(num, self.size_pt)
            safe_den = _ensure_non_empty(den, self.size_pt)
            if cmd == "sfrac":
                return [m_sfrac(safe_num, safe_den, size_pt=max(10.0, self.size_pt - 1))]
            if cmd == "binom":
                inner_f = m_frac(safe_num, safe_den, size_pt=self.size_pt, style="noBar")
                return [m_delim([[inner_f]], beg="(", end=")")]
            return [m_frac(safe_num, safe_den, size_pt=self.size_pt, style="bar")]

        # 2. Căn thức: \sqrt{x} và \sqrt[n]{x}
        if cmd == "sqrt":
            deg_items = self._parse_optional_bracket_arg(style_override=style_override)
            rad_items = self._parse_required_arg(style_override=style_override)
            safe_rad = _ensure_non_empty(rad_items, self.size_pt)
            if deg_items is not None:
                return [_m_rad_with_deg(safe_rad, deg_items, size_pt=self.size_pt)]
            return [m_rad(safe_rad, size_pt=self.size_pt)]

        # 3. Ngoặc co giãn: \left ... \right (hỗ trợ cả \middle|)
        if cmd == "left":
            return [self._parse_left_right(style_override=style_override)]

        # 4. Môi trường: \begin{...} ... \end{...}
        if cmd == "begin":
            return [self._parse_environment()]

        # 5. Dấu mũ & vector: <m:acc>
        if cmd in ACCENT_COMMANDS:
            arg = self._parse_required_arg(style_override=style_override)
            return [_m_acc(arg, ACCENT_COMMANDS[cmd], size_pt=self.size_pt)]

        # 6. Gạch ngang trên/dưới: <m:bar>
        if cmd == "overline":
            arg = self._parse_required_arg(style_override=style_override)
            return [_m_bar(arg, pos="top", size_pt=self.size_pt)]
        if cmd == "underline":
            arg = self._parse_required_arg(style_override=style_override)
            return [_m_bar(arg, pos="bot", size_pt=self.size_pt)]

        # 7. Khối văn bản thẳng bảo toàn khoảng trắng: \text, \textrm, \mbox, \operatorname
        if cmd in ("text", "textrm", "mbox", "operatorname"):
            raw = self._parse_raw_text_arg()
            return [m_t(raw, size_pt=self.size_pt)] if raw else []
        if cmd == "textbf":
            raw = self._parse_raw_text_arg()
            return [m_b(raw, size_pt=self.size_pt)] if raw else []
        if cmd == "textit":
            raw = self._parse_raw_text_arg()
            return [m_v(raw, size_pt=self.size_pt)] if raw else []

        # 8. Lệnh định dạng kiểu chữ toán học
        if cmd == "mathrm":
            return self._parse_required_arg(style_override="p")
        if cmd == "mathbf":
            return self._parse_required_arg(style_override="b")
        if cmd in ("boldsymbol", "bm"):
            return self._parse_required_arg(style_override="bi")
        if cmd == "mathit":
            return self._parse_required_arg(style_override="i")
        if cmd == "mathbb":
            raw = self._parse_raw_text_arg()
            return [m_t(_to_blackboard_bold(raw), size_pt=self.size_pt)] if raw else []
        if cmd == "mathcal":
            raw = self._parse_raw_text_arg()
            return [m_t(_to_math_script(raw), size_pt=self.size_pt)] if raw else []

        # 9. Toán tử hàm đứng thẳng ISO 80000-2
        if cmd in UPRIGHT_OPERATORS:
            return [m_t(UPRIGHT_OPERATORS[cmd], size_pt=self.size_pt)]

        # 10. Chữ cái Hy Lạp
        if cmd in GREEK_LOWER:
            return [self._styled_run(GREEK_LOWER[cmd], is_variable=True, style_override=style_override)]
        if cmd in GREEK_UPPER:
            return [self._styled_run(GREEK_UPPER[cmd], is_variable=False, style_override=style_override)]

        # 11. Ký hiệu quan hệ, mũi tên, toán tử
        if cmd in SYMBOLS_UPRIGHT:
            return [self._styled_run(SYMBOLS_UPRIGHT[cmd], is_variable=False, style_override=style_override)]

        # 12. Lệnh khoảng trắng
        if cmd in SPACING_COMMANDS:
            sp = SPACING_COMMANDS[cmd]
            return [m_t(sp, size_pt=self.size_pt)] if sp else []

        # 13. Tiền tố cỡ ngoặc / kiểu hiển thị (bỏ qua an toàn không cảnh báo)
        if cmd in _SIZING_PREFIXES:
            return []

        # 14. \pmod{m} -> (mod m)
        if cmd == "pmod":
            arg = self._parse_required_arg(style_override=style_override)
            inner = [m_t("mod\u2009", size_pt=self.size_pt)] + _ensure_non_empty(arg, self.size_pt)
            return [m_delim([inner], beg="(", end=")")]

        # 15. Fallback an toàn cho macro không nhận diện
        self._warn(f"Macro LaTeX chưa hỗ trợ '\\{cmd}' tại vị trí {tok.pos}; render chữ thẳng an toàn")
        return [m_t(cmd, size_pt=self.size_pt)]

    def _read_delim_char(self) -> str:
        """Đọc ký tự dấu ngoặc đi liền sau `\\left`, `\\right` hoặc `\\middle`."""
        tok = self._next(skip_ws=True)
        if tok is None:
            return ""
        if tok.kind == "LBRACK":
            return "["
        if tok.kind == "RBRACK":
            return "]"
        if tok.kind == "CHAR" and tok.value in _DELIM_CHAR_MAP:
            return _DELIM_CHAR_MAP[tok.value]
        if tok.kind == "CMD" and tok.value in _DELIM_CHAR_MAP:
            return _DELIM_CHAR_MAP[tok.value]
        self._warn(f"Dấu ngoặc không hợp lệ '{tok.value}' sau \\left/\\right tại vị trí {tok.pos}")
        return tok.value if tok.kind == "CHAR" else ""

    def _parse_left_right(self, style_override: str | None = None) -> etree._Element:
        """Phân tích khối `\\left<beg> ... \\right<end>`, hỗ trợ `\\middle|` và chống bọc ngoặc đôi."""
        beg_ch = self._read_delim_char()
        segments: list[list[etree._Element]] = []
        sep_ch: str | None = None

        while True:
            part = self._parse_sequence(
                stop_kinds={"RBRACE"},
                stop_cmds={"right", "middle", "end"},
                style_override=style_override,
            )
            segments.append(part)
            nxt = self._peek(skip_ws=True)
            if nxt is not None and nxt.kind == "CMD" and nxt.value == "middle":
                self._next(skip_ws=True)
                sep_ch = self._read_delim_char() or "|"
                continue
            break

        end_ch = ""
        nxt = self._peek(skip_ws=True)
        if nxt is not None and nxt.kind == "CMD" and nxt.value == "right":
            self._next(skip_ws=True)
            end_ch = self._read_delim_char()
        else:
            self._warn("Thiếu '\\right' khớp với '\\left'; tự đóng ngoặc an toàn")

        # Tránh bọc ngoặc đôi khi \left(...\right) bao trực tiếp \begin{array}{...|...}
        if (
            len(segments) == 1
            and len(segments[0]) == 1
            and id(segments[0][0]) in self._augmented_array_nodes
        ):
            aug_el = segments[0][0]
            dPr = aug_el.find(f"{M}dPr")
            if dPr is not None:
                beg_el = dPr.find(f"{M}begChr")
                end_el = dPr.find(f"{M}endChr")
                if beg_el is not None:
                    beg_el.set(f"{M}val", beg_ch)
                if end_el is not None:
                    end_el.set(f"{M}val", end_ch)
            return aug_el

        if len(segments) == 1:
            # BẮT BUỘC bọc 2 lớp [inner] để m_delim chỉ sinh 1 thẻ <m:e> (không tự chèn dấu |)
            inner_safe = _ensure_non_empty(segments[0], self.size_pt)
            return m_delim([inner_safe], beg=beg_ch, end=end_ch)

        safe_parts = [_ensure_non_empty(seg, self.size_pt) for seg in segments]
        return m_delim(safe_parts, beg=beg_ch, end=end_ch, sep=sep_ch or "|")

    def _parse_environment(self) -> etree._Element:
        """Phân tích môi trường `\\begin{env} ... \\end{env}` (ma trận, cases, array mở rộng, aligned)."""
        env_name = self._parse_raw_text_arg().strip()
        col_spec = ""
        if env_name == "array":
            col_spec = self._parse_raw_text_arg().strip()

        rows = self._parse_matrix_rows(env_name)

        # Đọc \end{env_name} nếu còn trong luồng token
        nxt = self._peek(skip_ws=True)
        if nxt is not None and nxt.kind == "CMD" and nxt.value == "end":
            self._next(skip_ws=True)
            end_name = self._parse_raw_text_arg().strip()
            if end_name != env_name:
                self._warn(f"Môi trường '\\begin{{{env_name}}}' đóng bằng '\\end{{{end_name}}}'")
        else:
            self._warn(f"Thiếu '\\end{{{env_name}}}' đóng môi trường")

        if not rows:
            rows = [[[m_t(_SAFE_PLACEHOLDER, size_pt=self.size_pt)]]]

        # 1. Ma trận chuẩn (pmatrix, bmatrix, vmatrix, Vmatrix, Bmatrix, matrix, smallmatrix)
        if env_name in _MATRIX_ENV_DELIMS:
            beg, end = _MATRIX_ENV_DELIMS[env_name]
            mat_size = max(9.0, self.size_pt - 2.0) if env_name == "smallmatrix" else self.size_pt
            normalized = self._normalize_grid_rows(rows, mat_size)
            if beg is None:
                return m_grid(normalized, jc="center", size_pt=mat_size)
            return m_mat(normalized, beg=beg, end=end, size_pt=mat_size)

        # 2. Hệ phương trình / hàm từng khúc: dùng m_cases của omml_builder
        if env_name in ("cases", "dcases", "rcases"):
            lines: list[list[etree._Element]] = []
            for row in rows:
                line_nodes: list[etree._Element] = []
                for idx, cell in enumerate(row):
                    if idx > 0 and cell:
                        line_nodes.append(m_t("\u2003", size_pt=self.size_pt))
                    line_nodes.extend(cell)
                lines.append(_ensure_non_empty(line_nodes, self.size_pt))
            return m_cases(lines, size_pt=self.size_pt)

        # 3. Môi trường array (hỗ trợ vách ngăn `|` biên dịch thành m_aug!)
        if env_name == "array":
            return self._build_array_omml(col_spec, rows)

        # 4. Các môi trường căn nhiều dòng (aligned, align, align*, gathered, gather)
        if env_name in ("aligned", "align", "align*", "gathered", "gather", "gather*"):
            normalized = self._normalize_grid_rows(rows, self.size_pt)
            jc = "left" if env_name.startswith("align") else "center"
            return m_grid(normalized, jc=jc, size_pt=self.size_pt)

        # 5. Fallback an toàn cho môi trường lạ
        self._warn(f"Môi trường '\\begin{{{env_name}}}' chưa hỗ trợ; render dạng lưới phẳng")
        return m_grid(self._normalize_grid_rows(rows, self.size_pt), jc="center", size_pt=self.size_pt)

    def _parse_matrix_rows(self, env_name: str) -> list[list[list[etree._Element]]]:
        """Đọc các hàng (phân tách bởi `\\\\` / `\\cr`) và các ô (phân tách bởi `&`)."""
        rows: list[list[list[etree._Element]]] = []
        current_row: list[list[etree._Element]] = []

        while True:
            cell = self._parse_sequence(
                stop_kinds={"AMP", "NEWLINE", "RBRACE"},
                stop_cmds={"end", "cr", "hline"},
            )
            current_row.append(cell)

            tok = self._peek(skip_ws=True)
            if tok is None:
                break
            if tok.kind == "CMD" and tok.value == "end":
                break
            if tok.kind == "AMP":
                self._next(skip_ws=True)
                continue
            if tok.kind == "NEWLINE" or (tok.kind == "CMD" and tok.value == "cr"):
                self._next(skip_ws=True)
                # Bỏ qua khoảng giãn hàng tùy chọn như \\[4pt]
                if self._peek(skip_ws=True) is not None and self._peek(skip_ws=True).kind == "LBRACK":
                    self._parse_optional_bracket_arg()
                # Bỏ qua \hline đứng ngay sau ngắt hàng
                while True:
                    p = self._peek(skip_ws=True)
                    if p is not None and p.kind == "CMD" and p.value == "hline":
                        self._next(skip_ws=True)
                    else:
                        break
                rows.append(current_row)
                current_row = []
                # Nếu ngay sau \\ là \end{...} thì không thêm hàng rỗng ở cuối
                after = self._peek(skip_ws=True)
                if after is not None and after.kind == "CMD" and after.value == "end":
                    break
                continue
            if tok.kind == "CMD" and tok.value == "hline":
                self._next(skip_ws=True)
                continue
            # Dấu ngoặc thừa
            self._next(skip_ws=True)

        if current_row and any(cell for cell in current_row):
            rows.append(current_row)
        return rows

    def _normalize_grid_rows(
        self,
        rows: list[list[list[etree._Element]]],
        size_pt: float,
    ) -> list[list[list[etree._Element]]]:
        """Chuẩn hóa số cột các hàng trong ma trận và đảm bảo mọi ô không rỗng."""
        ncols = max((len(r) for r in rows), default=1)
        out: list[list[list[etree._Element]]] = []
        for r in rows:
            padded = [_ensure_non_empty(c, size_pt) for c in r]
            while len(padded) < ncols:
                padded.append([m_t(_SAFE_PLACEHOLDER, size_pt=size_pt)])
            out.append(padded)
        return out

    def _build_array_omml(self, col_spec: str, rows: list[list[list[etree._Element]]]) -> etree._Element:
        """Biên dịch `\\begin{array}{col_spec}`: nếu có `|` thì tách nhóm sang `m_aug`."""
        # Lọc các ký tự căn cột (l, c, r) và vách ngăn `|`
        cleaned = re.sub(r"[^lcr|]", "", col_spec)
        if "|" in cleaned:
            parts = [seg for seg in cleaned.split("|") if seg]
            if len(parts) >= 2:
                group_sizes = [len(seg) for seg in parts]
                total_cols = sum(group_sizes)
                norm = self._normalize_grid_rows(rows, self.size_pt)
                # Mở rộng thêm cột đệm nếu số cột hàng thực tế ít hơn đặc tả
                for r in norm:
                    while len(r) < total_cols:
                        r.append([m_t(_SAFE_PLACEHOLDER, size_pt=self.size_pt)])

                if len(group_sizes) == 2:
                    split_at = group_sizes[0]
                    left_rows = [r[:split_at] for r in norm]
                    right_rows = [r[split_at:] for r in norm]
                    aug = m_aug(left_rows, right_rows, size_pt=self.size_pt)
                    self._augmented_array_nodes.add(id(aug))
                    return aug

                # Hỗ trợ nhiều vách ngăn (vd: c|c|c)
                grids: list[etree._Element] = []
                offset = 0
                for sz in group_sizes:
                    sub_rows = [r[offset : offset + sz] for r in norm]
                    grids.append(m_grid(sub_rows, jc="center", size_pt=self.size_pt))
                    offset += sz
                aug_multi = m_delim(grids, beg="(", end=")", sep="|")
                self._augmented_array_nodes.add(id(aug_multi))
                return aug_multi

        jc_map = {"l": "left", "c": "center", "r": "right"}
        first_align = next((ch for ch in cleaned if ch in jc_map), "c")
        return m_grid(self._normalize_grid_rows(rows, self.size_pt), jc=jc_map[first_align], size_pt=self.size_pt)

    def _parse_required_arg(self, style_override: str | None = None) -> list[etree._Element]:
        """Đọc đối số bắt buộc: nhóm `{...}` hoặc 1 nguyên tử đơn (tách 1 chữ số cho `\\frac12`)."""
        tok = self._peek(skip_ws=True)
        if tok is None:
            self._warn("Thiếu đối số bắt buộc ở cuối công thức LaTeX")
            return []
        if tok.kind == "LBRACE":
            return self._parse_atom(style_override=style_override)
        if tok.kind == "NUMBER" and len(tok.value) > 1:
            # Quy tắc LaTeX chuẩn: đối số không có ngoặc nhọn chỉ lấy 1 ký tự đầu (vd: \frac12)
            self._next(skip_ws=True)
            first_ch = tok.value[0]
            rest = tok.value[1:]
            # Chèn phần còn lại trở lại luồng token ngay tại vị trí hiện hành
            rest_kind = "NUMBER" if rest[0].isdigit() else "CHAR"
            self.tokens.insert(self.pos, Token(rest_kind, rest, tok.pos + 1))
            return [self._styled_run(first_ch, is_variable=False, style_override=style_override)]
        return self._parse_atom(style_override=style_override)

    def _parse_optional_bracket_arg(self, style_override: str | None = None) -> list[etree._Element] | None:
        """Đọc đối số tùy chọn `[...]` (ví dụ bậc căn của `\\sqrt[3]{x}`)."""
        tok = self._peek(skip_ws=True)
        if tok is None or tok.kind != "LBRACK":
            return None
        self._next(skip_ws=True)
        items = self._parse_sequence(stop_kinds={"RBRACK", "RBRACE"}, stop_cmds=set(), style_override=style_override)
        end_tok = self._peek(skip_ws=True)
        if end_tok is not None and end_tok.kind == "RBRACK":
            self._next(skip_ws=True)
        else:
            self._warn("Thiếu dấu ']' đóng đối số tùy chọn")
        return items

    def _parse_raw_text_arg(self) -> str:
        """Đọc đối số chuỗi thuần bảo toàn khoảng trắng cho `\\text{...}`, `\\begin{...}`, `\\mathbb{...}`."""
        tok = self._peek(skip_ws=True)
        if tok is None:
            return ""
        if tok.kind != "LBRACE":
            single = self._next(skip_ws=True)
            if single is None:
                return ""
            return single.value

        self._next(skip_ws=True)  # ăn '{'
        depth = 1
        chunks: list[str] = []
        while self.pos < len(self.tokens) and depth > 0:
            t = self.tokens[self.pos]
            self.pos += 1
            if t.kind == "LBRACE":
                depth += 1
                chunks.append("{")
            elif t.kind == "RBRACE":
                depth -= 1
                if depth > 0:
                    chunks.append("}")
            elif t.kind == "CMD":
                if t.value in SYMBOLS_UPRIGHT:
                    chunks.append(SYMBOLS_UPRIGHT[t.value])
                elif t.value in SPACING_COMMANDS:
                    chunks.append(SPACING_COMMANDS[t.value] or " ")
                elif t.value in GREEK_LOWER:
                    chunks.append(GREEK_LOWER[t.value])
                elif t.value in GREEK_UPPER:
                    chunks.append(GREEK_UPPER[t.value])
                else:
                    chunks.append(t.value)
            elif t.kind == "WS":
                chunks.append(" ")
            else:
                chunks.append(t.value)
        return "".join(chunks)


# ---------------------------------------------------------------------------
# API Công khai
# ---------------------------------------------------------------------------


def latex_to_omml_children(latex_str: str, display: bool = False, size_pt: float = 12) -> list[etree._Element]:
    """Biên dịch chuỗi LaTeX thành danh sách phần tử con trực tiếp bên trong `<m:oMath>`."""
    if not latex_str or not latex_str.strip():
        return [m_t(_SAFE_PLACEHOLDER, size_pt=size_pt)]
    tokens = tokenize_latex(latex_str)
    parser = _LatexOmmlParser(tokens, size_pt=size_pt, display=display)
    nodes = parser.parse_all()
    return _ensure_non_empty(nodes, size_pt=size_pt)


def latex_to_omml(latex_str: str, display: bool = False, size_pt: float = 12) -> etree._Element:
    """Biên dịch chuỗi LaTeX sang phần tử OMML `<m:oMath>` (inline) hoặc `<m:oMathPara>` (display)."""
    children = latex_to_omml_children(latex_str, display=display, size_pt=size_pt)
    if display:
        return m_omath_para(children)
    return m_omath(children)


def _set_table_fixed_width(table: Any, width_cm: float) -> None:
    """Thiết lập chiều rộng cố định (`tblLayout=fixed`) cho bảng công thức có đánh số."""
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(f"{W}type", "fixed")
    tblPr.append(layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(f"{W}w", str(int(round(width_cm * 566.929))))
    tblW.set(f"{W}type", "dxa")
    tblPr.append(tblW)


def _set_cell_width_dxa(cell: Any, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(f"{W}tcW")
    if old is not None:
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(f"{W}w", str(int(round(width_cm * 566.929))))
    tcW.set(f"{W}type", "dxa")
    tcPr.append(tcW)


def _set_compact_cell_margins(table: Any, top: int = 20, bottom: int = 20, left: int = 40, right: int = 40) -> None:
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(f"{W}w", str(val))
        node.set(f"{W}type", "dxa")
        mar.append(node)
    tblPr.append(mar)


def add_latex_math_para(
    doc: Any,
    latex_str: str,
    space_before: float = 3,
    space_after: float = 6,
    keep_with_next: bool = False,
    equation_number: str | None = None,
    size_pt: float = 12,
    total_width_cm: float = 15.5,
) -> Any:
    """Chèn công thức toán học căn giữa từ chuỗi LaTeX; hỗ trợ đánh số phương trình căn phải.

    Khi có `equation_number` (ví dụ `"(1.1)"`), hàm tạo bảng không viền 3 cột đối xứng
    `[cột đệm | công thức OMML căn giữa | số phương trình căn phải]` để phương trình
    luôn đúng tâm khổ chữ A4 và số phương trình thẳng hàng lề phải (đủ 4 thuộc tính font).
    """
    children = latex_to_omml_children(latex_str, display=True, size_pt=size_pt)

    if not equation_number:
        return add_math_para(
            doc,
            children,
            space_before=space_before,
            space_after=space_after,
            keep_with_next=keep_with_next,
        )

    side_cm = min(2.2, total_width_cm * 0.16)
    center_cm = max(4.0, total_width_cm - 2.0 * side_cm)
    col_widths = (side_cm, center_cm, side_cm)

    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_fixed_width(tbl, total_width_cm)
    set_table_borderless(tbl)
    _set_compact_cell_margins(tbl)
    prevent_table_row_splits(tbl)

    row = tbl.rows[0]
    for ci, w_cm in enumerate(col_widths):
        cell = row.cells[ci]
        _set_cell_width_dxa(cell, w_cm)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Cột 0: cột đệm cân xứng bên trái
    p0 = row.cells[0].paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p0.paragraph_format.space_before = Pt(space_before)
    p0.paragraph_format.space_after = Pt(space_after)
    p0.paragraph_format.first_line_indent = Pt(0)
    p0.paragraph_format.keep_with_next = keep_with_next

    # Cột 1: công thức OMML hiển thị căn giữa
    p1 = row.cells[1].paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(space_before)
    p1.paragraph_format.space_after = Pt(space_after)
    p1.paragraph_format.line_spacing = 1.15
    p1.paragraph_format.first_line_indent = Pt(0)
    p1.paragraph_format.keep_with_next = keep_with_next
    p1._element.append(m_omath_para(children))

    # Cột 2: số phương trình căn phải, gán đủ 4 nhóm font Times New Roman
    p2 = row.cells[2].paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.space_before = Pt(space_before)
    p2.paragraph_format.space_after = Pt(space_after)
    p2.paragraph_format.first_line_indent = Pt(0)
    p2.paragraph_format.keep_with_next = keep_with_next
    run_num = p2.add_run(str(equation_number))
    set_rfonts_all(run_num, "Times New Roman")
    run_num.font.size = Pt(size_pt)
    run_num.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    return tbl


def parse_inline_latex_segments(text_with_dollars: str, size_pt: float = 12) -> list[Any]:
    """Tách đoạn văn xuôi chứa `$...$` thành danh sách `str` và `("m", omml_children)`.

    Kết quả dùng trực tiếp với `omml_builder.add_body_para(doc, segments, ...)`.
    Dấu đô la được thoát `\\$` được giữ nguyên là ký tự `$` trong văn bản thường.
    """
    if not text_with_dollars:
        return []

    segments: list[Any] = []
    text_buf: list[str] = []
    n = len(text_with_dollars)
    i = 0

    def _flush_text() -> None:
        if text_buf:
            segments.append("".join(text_buf))
            text_buf.clear()

    while i < n:
        ch = text_with_dollars[i]

        # Thoát dấu đô la: \$ -> ký tự $ thông thường trong văn xuôi
        if ch == "\\" and i + 1 < n and text_with_dollars[i + 1] == "$":
            text_buf.append("$")
            i += 2
            continue

        if ch == "$":
            # Hỗ trợ cả $$...$$ lẫn $...$
            is_double = i + 1 < n and text_with_dollars[i + 1] == "$"
            delim = "$$" if is_double else "$"
            start = i + len(delim)

            # Tìm dấu đóng khớp (bỏ qua \$ đã thoát bên trong biểu thức toán)
            j = start
            found = -1
            while j < n:
                if text_with_dollars[j] == "\\" and j + 1 < n and text_with_dollars[j + 1] == "$":
                    j += 2
                    continue
                if is_double:
                    if text_with_dollars[j : j + 2] == "$$":
                        found = j
                        break
                else:
                    if text_with_dollars[j] == "$":
                        found = j
                        break
                j += 1

            if found != -1 and found > start:
                math_src = text_with_dollars[start:found]
                _flush_text()
                omml_children = latex_to_omml_children(math_src, display=False, size_pt=size_pt)
                segments.append(("m", omml_children))
                i = found + len(delim)
                continue

            # Dấu $ lẻ không có cặp đóng -> giữ nguyên làm ký tự thường
            text_buf.append(delim)
            i = start
            continue

        text_buf.append(ch)
        i += 1

    _flush_text()
    return segments


def _has_meaningful_content(container: etree._Element) -> bool:
    """Kiểm tra một thẻ chứa OMML (`<m:e>`, `<m:num>`, `<m:den>`, `<m:sub>`, `<m:sup>`, `<m:deg>`) có phần tử con."""
    return len(container) > 0


def validate_omml_tree(el: etree._Element) -> tuple[bool, list[str]]:
    """Kiểm định tính hợp lệ cấu trúc ECMA-376 của cây XML OMML.

    Trả về `(is_valid, errors)` kiểm tra các bẫy nghiêm trọng của Microsoft Word:
    - `<m:sSup>`, `<m:sSub>`, `<m:sSubSup>` không có `<m:e>` rỗng, và đủ `<m:sub>`/`<m:sup>` không rỗng.
    - `<m:rad>` có đủ thẻ `<m:deg>` và `<m:e>` không rỗng (nếu `degHide="0"` thì `<m:deg>` phải không rỗng).
    - `<m:f>` có đủ `<m:num>` và `<m:den>` đều không rỗng.
    - `<m:nary>` có đủ `<m:sub>`, `<m:sup>` và `<m:e>` không rỗng.
    - `<m:acc>`, `<m:bar>`, `<m:limLow>`, `<m:limUpp>`, `<m:d>` không có `<m:e>` rỗng.
    - Không có `<m:oMath>` lồng trong `<m:oMath>`.
    """
    errors: list[str] = []
    if el is None:
        return False, ["Phần tử OMML đầu vào là None"]

    for node in el.iter():
        if not isinstance(node.tag, str) or not node.tag.startswith(M):
            continue
        local = node.tag[len(M) :]

        if local == "oMath":
            # Cấm lồng <m:oMath> trực tiếp bên trong <m:oMath>
            parent = node.getparent()
            while parent is not None:
                if parent.tag == f"{M}oMath":
                    errors.append("Phát hiện <m:oMath> lồng bên trong <m:oMath>")
                    break
                parent = parent.getparent()

        elif local in ("sSup", "sSub", "sSubSup"):
            e_el = node.find(f"{M}e")
            if e_el is None or not _has_meaningful_content(e_el):
                errors.append(f"<{local}> có thẻ <m:e> bị thiếu hoặc rỗng")
            if local in ("sSub", "sSubSup"):
                sub_el = node.find(f"{M}sub")
                if sub_el is None or not _has_meaningful_content(sub_el):
                    errors.append(f"<{local}> có thẻ <m:sub> bị thiếu hoặc rỗng")
            if local in ("sSup", "sSubSup"):
                sup_el = node.find(f"{M}sup")
                if sup_el is None or not _has_meaningful_content(sup_el):
                    errors.append(f"<{local}> có thẻ <m:sup> bị thiếu hoặc rỗng")

        elif local == "rad":
            deg_el = node.find(f"{M}deg")
            e_el = node.find(f"{M}e")
            if deg_el is None:
                errors.append("<rad> thiếu thẻ bắt buộc <m:deg>")
            if e_el is None or not _has_meaningful_content(e_el):
                errors.append("<rad> có thẻ <m:e> bị thiếu hoặc rỗng")
            radPr = node.find(f"{M}radPr")
            deg_hide = radPr.find(f"{M}degHide") if radPr is not None else None
            if deg_hide is not None and deg_hide.get(f"{M}val") == "0":
                if deg_el is None or not _has_meaningful_content(deg_el):
                    errors.append("<rad> đặt degHide='0' nhưng <m:deg> rỗng")

        elif local == "f":
            num_el = node.find(f"{M}num")
            den_el = node.find(f"{M}den")
            if num_el is None or not _has_meaningful_content(num_el):
                errors.append("<f> thiếu hoặc rỗng thẻ <m:num>")
            if den_el is None or not _has_meaningful_content(den_el):
                errors.append("<f> thiếu hoặc rỗng thẻ <m:den>")

        elif local == "nary":
            sub_el = node.find(f"{M}sub")
            sup_el = node.find(f"{M}sup")
            e_el = node.find(f"{M}e")
            if sub_el is None or sup_el is None:
                errors.append("<nary> thiếu thẻ bắt buộc <m:sub> hoặc <m:sup>")
            if e_el is None or not _has_meaningful_content(e_el):
                errors.append("<nary> có thẻ <m:e> bị thiếu hoặc rỗng")

        elif local in ("acc", "bar"):
            e_el = node.find(f"{M}e")
            if e_el is None or not _has_meaningful_content(e_el):
                errors.append(f"<{local}> có thẻ <m:e> bị thiếu hoặc rỗng")

        elif local in ("limLow", "limUpp"):
            e_el = node.find(f"{M}e")
            lim_el = node.find(f"{M}lim")
            if e_el is None or not _has_meaningful_content(e_el):
                errors.append(f"<{local}> có thẻ <m:e> bị thiếu hoặc rỗng")
            if lim_el is None or not _has_meaningful_content(lim_el):
                errors.append(f"<{local}> có thẻ <m:lim> bị thiếu hoặc rỗng")

        elif local == "d":
            e_list = node.findall(f"{M}e")
            if not e_list:
                errors.append("<d> thiếu thẻ <m:e>")
            for idx, e_el in enumerate(e_list):
                if not _has_meaningful_content(e_el):
                    errors.append(f"<d> có thẻ <m:e> thứ {idx + 1} bị rỗng")

    return len(errors) == 0, errors


__all__ = [
    "add_latex_math_para",
    "latex_to_omml",
    "latex_to_omml_children",
    "parse_inline_latex_segments",
    "tokenize_latex",
    "validate_omml_tree",
]
