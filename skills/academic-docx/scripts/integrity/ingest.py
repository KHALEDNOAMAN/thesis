"""Tầng Đọc Tài liệu Đa định dạng, Tạo Whitelist, Pháp y Tệp & Quét Gian lận Chữ ẩn.

Thiết kế trung tính 100% cho mọi loại tài liệu học thuật (`.docx`, `.dotx`,
`.pdf`, `.md`, `.txt`), không gắn cứng tên trường hay đường dẫn cá nhân:
1. Trích xuất đầy đủ văn bản, đoạn văn, công thức Word Equation OMML (qua bộ
   duyệt đệ quy chuẩn ECMA-376), tự động nối dòng mềm của PDF và phân đoạn theo
   chương/mục/bài tập (`sections`), tách riêng Mục lục và Tài liệu tham khảo.
2. Xây dựng tập Whitelist động từ bất kỳ tệp/thư mục biểu mẫu, đề bài hoặc
   rubric nào do người dùng cung cấp để trừ sạch trùng lặp hợp lệ.
3. Giám định pháp y tệp nguồn (OOXML `w:rsidR`, `TotalTime`, `customXml`,
   font CJK fallback; PDF `/Info` và kiểm tra toàn vẹn trang PDF 3 tín hiệu
   cross-platform không phụ thuộc POSIX `dirfd`).
4. Quét thủ thuật lách kiểm tra đạo văn/AI: chữ trắng/tàng hình, chữ siêu nhỏ
   `<= 2pt`, ký tự độ rộng bằng không (`U+200B..U+200F`, `U+FEFF`) và ký tự
   đồng hình Cyrillic/Hy Lạp trộn vào từ Latin/tiếng Việt.
"""
from __future__ import annotations

import collections
import hashlib
import logging
import os
import re
import unicodedata
import zipfile
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF
from lxml import etree

try:
    fitz.TOOLS.mupdf_display_errors(False)
except Exception:
    pass

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Namespace OOXML & Hằng số Nhận diện
# ---------------------------------------------------------------------------

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"

SUPPORTED_EXTENSIONS = frozenset({".docx", ".dotx", ".pdf", ".md", ".markdown", ".txt"})

_GENERIC_AUTHORS: frozenset[str] = frozenset(
    {
        "admin",
        "administrator",
        "user",
        "hp",
        "dell",
        "lenovo",
        "acer",
        "asus",
        "microsoft",
        "windows user",
        "desktop",
        "owner",
        "author",
        "student",
    }
)

_PROGRAMMATIC_PDF_TOOLS: tuple[str, ...] = (
    "reportlab",
    "fpdf",
    "pyfpdf",
    "weasyprint",
    "wkhtmltopdf",
    "pdfkit",
    "pymupdf",
    "fitz",
    "headlesschrome",
    "chromium",
    "playwright",
    "puppeteer",
    "pandoc",
    "typst",
    "xelatex",
    "pdflatex",
    "lualatex",
)

_UNEXPECTED_CJK_FONTS: tuple[str, ...] = (
    "yugothic",
    "yu gothic",
    "yumincho",
    "yu mincho",
    "msgothic",
    "ms gothic",
    "msmincho",
    "ms mincho",
    "simsun",
    "simhei",
    "mingliu",
    "malgun",
    "meiryo",
    "hiragino",
)

_PROSE_UNICODE_MATH_CHARS: frozenset[str] = frozenset(
    "⟺⇒⇐⇔→←↔∈∉∀∃≠≤≥≈≡±×·√∑∏∫∞ℝℤℕℚℂ∅⊂⊆⊃⊇∪∩⊥∥‖∇∂"
)

_ZERO_WIDTH_CHARS: dict[str, str] = {
    "\u200b": "ZERO WIDTH SPACE (U+200B)",
    "\u200c": "ZERO WIDTH NON-JOINER (U+200C)",
    "\u200d": "ZERO WIDTH JOINER (U+200D)",
    "\u2060": "WORD JOINER (U+2060)",
    "\ufeff": "BOM / ZERO WIDTH NO-BREAK SPACE (U+FEFF)",
}

# Các ký tự Cyrillic/Hy Lạp hay bị dùng thay chữ Latin trong thủ thuật lách Turnitin
_HOMOGLYPH_CONFUSABLES: dict[str, str] = {
    "\u0430": "Cyrillic 'а' (giống 'a')",
    "\u0435": "Cyrillic 'е' (giống 'e')",
    "\u043e": "Cyrillic 'о' (giống 'o')",
    "\u0440": "Cyrillic 'р' (giống 'p')",
    "\u0441": "Cyrillic 'с' (giống 'c')",
    "\u0443": "Cyrillic 'у' (giống 'y')",
    "\u0445": "Cyrillic 'х' (giống 'x')",
    "\u0456": "Cyrillic 'і' (giống 'i')",
    "\u0410": "Cyrillic 'А' (giống 'A')",
    "\u0412": "Cyrillic 'В' (giống 'B')",
    "\u0415": "Cyrillic 'Е' (giống 'E')",
    "\u041a": "Cyrillic 'К' (giống 'K')",
    "\u041c": "Cyrillic 'М' (giống 'M')",
    "\u041d": "Cyrillic 'Н' (giống 'H')",
    "\u041e": "Cyrillic 'О' (giống 'O')",
    "\u0420": "Cyrillic 'Р' (giống 'P')",
    "\u0421": "Cyrillic 'С' (giống 'C')",
    "\u0422": "Cyrillic 'Т' (giống 'T')",
    "\u0425": "Cyrillic 'Х' (giống 'X')",
    "\u03bf": "Greek 'ο' (giống 'o')",
    "\u03b1": "Greek 'α' (trộn trong từ chữ cái)",
}

_VI_DIACRITIC_RE = re.compile(
    r"[ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]",
    re.IGNORECASE,
)

_VI_STOP_HINT: frozenset[str] = frozenset(
    {
        "của", "và", "các", "trong", "được", "không", "với", "bằng", "cho",
        "này", "là", "từ", "bài", "phương", "trình", "kết", "luận", "mô", "hình",
    }
)
_EN_STOP_HINT: frozenset[str] = frozenset(
    {
        "the", "and", "for", "with", "that", "from", "this", "which", "method",
        "results", "analysis", "model", "data", "table", "figure", "conclusion",
    }
)

_ABBREV_RE = re.compile(
    r"\b(?:e\.g|i\.e|et al|Fig|Eq|Eqs|Thm|Def|Sec|Ref|Refs|Prof|Dr|Mr|Mrs|Ms|vs|No|Vol|pp|p|Ch|Chap|approx|etc|ThS|TS|PGS|GS|TP)\.$",
    re.IGNORECASE,
)

_SECTION_HEADING_RE = re.compile(
    r"^(?:#{1,4}\s+)?(?:"
    r"(?:chương|chapter)\s+\d+[\.:\s-]*.*|"
    r"(?:bài|câu|exercise|problem|task)\s+\d+(?:\.\d+)?[\.:\s-]*.*|"
    r"\d+(?:\.\d+){0,2}\.?\s+[A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ].*|"
    r"(?:tóm\s+tắt|abstract|mở\s+đầu|giới\s+thiệu|introduction|cơ\s+sở\s+lý\s+thuyết|"
    r"tổng\s+quan|literature\s+review|phương\s+pháp|methodology|methods|kết\s+quả|results|"
    r"thảo\s+luận|discussion|kết\s+luận|conclusion|tài\s+liệu\s+tham\s+khảo|references|bibliography)\b.*"
    r")$",
    re.IGNORECASE | re.UNICODE,
)

_REF_SECTION_RE = re.compile(
    r"^(?:#{1,4}\s+)?(?:\d+[\.\s]+)?(?:danh\s+mục\s+)?(?:tài\s+liệu\s+tham\s+khảo|references|bibliography)\b",
    re.IGNORECASE | re.UNICODE,
)

_TOC_SECTION_RE = re.compile(
    r"^(?:#{1,4}\s+)?(?:mục\s+lục|table\s+of\s+contents|danh\s+mục\s+(?:hình|bảng|chữ\s+viết\s+tắt)|list\s+of\s+(?:figures|tables|abbreviations))\s*$",
    re.IGNORECASE | re.UNICODE,
)

_HEADING_OR_BULLET_LINE_RE = re.compile(
    r"^(?:[\uf0b7•\-–—*+#]|\d+(?:\.\d+)*\.?\s|Bước\s+\d|Step\s+\d|Câu\s+\d|Bài\s+\d|Exercise\s+\d|Chương\s+\d|Chapter\s+\d|Kết\s+luận|Conclusion)",
    re.IGNORECASE | re.UNICODE,
)


# ---------------------------------------------------------------------------
# Chuẩn hóa văn bản & ký tự toán học
# ---------------------------------------------------------------------------


def normalize_math_unicode(text: str) -> str:
    """Chuyển chữ cái toán in nghiêng/đậm Unicode (U+1D400..U+1D7FF) về dạng chuẩn, giữ dấu tiếng Việt NFC."""
    if not text:
        return ""
    out: list[str] = []
    for ch in text:
        cp = ord(ch)
        if 0x1D400 <= cp <= 0x1D7FF:
            out.append(unicodedata.normalize("NFKC", ch))
        elif ch in ("\u211d", "\u2124", "\u2115", "\u211a", "\u2102"):
            out.append({"\u211d": "R", "\u2124": "Z", "\u2115": "N", "\u211a": "Q", "\u2102": "C"}[ch])
        else:
            out.append(ch)
    return unicodedata.normalize("NFC", "".join(out))


def normalize_for_shingling(text: str) -> str:
    """Chuẩn hóa văn bản về dạng lowercase NFC nhất quán cho 5-word và 25-char shingles."""
    norm = normalize_math_unicode(text)
    norm = (
        norm.replace("\u2212", "-")
        .replace("\u2013", "-")
        .replace("\u2014", " ")
        .replace("\u00a0", " ")
        .replace("\uf0b7", " ")
        .replace("\uf076", " ")
    )
    norm = unicodedata.normalize("NFC", norm).lower()
    return re.sub(r"\s+", " ", norm).strip()


def tokenize_words_unicode(text: str) -> list[str]:
    """Tách từ giữ nguyên dấu tiếng Việt (NFC) và bỏ dấu câu."""
    return re.findall(r"[^\W_]+", normalize_for_shingling(text), flags=re.UNICODE)


def _compute_sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _compute_sha256_file(file_path: Path) -> str:
    digest = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def detect_language(text: str) -> str:
    """Phân loại ngôn ngữ ('vi', 'en', 'mixed') từ tỷ lệ dấu tiếng Việt và hư từ đặc trưng."""
    tokens = tokenize_words_unicode(text)
    if not tokens:
        return "en"
    vi_chars = sum(1 for t in tokens if _VI_DIACRITIC_RE.search(t))
    vi_stops = sum(1 for t in tokens if t in _VI_STOP_HINT)
    en_stops = sum(1 for t in tokens if t in _EN_STOP_HINT)
    vi_ratio = vi_chars / max(1, len(tokens))
    stop_total = max(1, vi_stops + en_stops)
    vi_share = vi_stops / stop_total
    en_share = en_stops / stop_total

    if vi_ratio >= 0.16 and vi_share >= 0.60:
        return "vi"
    if vi_ratio <= 0.04 and en_share >= 0.60:
        return "en"
    if vi_ratio >= 0.06 and vi_share >= 0.25 and en_share >= 0.25:
        return "mixed"
    return "vi" if vi_stops >= en_stops else "en"


def unwrap_pdf_soft_lines(lines: list[str]) -> list[str]:
    """Gộp các dòng bị ngắt mềm theo lề trang A4 của PDF thành đoạn văn liền mạch thực sự.

    Vì sao cần bước này: PyMuPDF ngắt từng dòng ngang khổ giấy A4 (~10–15 từ) thành một
    dòng riêng; nếu không nối lại sẽ gây ảo giác độ dài câu quá đồng đều (CV giả thấp).
    """
    merged: list[str] = []
    for raw_ln in lines:
        ln = raw_ln.strip()
        if not ln:
            continue
        if (
            merged
            and not re.search(r"[.!?:;]\s*$", merged[-1])
            and not _HEADING_OR_BULLET_LINE_RE.match(ln)
            and len(merged[-1]) < 480
        ):
            merged[-1] = f"{merged[-1]} {ln}"
        else:
            merged.append(ln)
    return merged


def split_sentences_bilingual(prose_text: str) -> list[str]:
    """Tách câu chuẩn cho cả tiếng Việt và tiếng Anh, tránh cắt nhầm viết tắt học thuật."""
    if not prose_text or not prose_text.strip():
        return []
    sentences: list[str] = []
    for para in unwrap_pdf_soft_lines(prose_text.splitlines()):
        p = re.sub(r"^(?:\d{1,2}\.\s+)", "", para.strip())
        if not p:
            continue
        candidates = re.split(
            r"(?<=[.!?])\s+(?=[A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ0-9(\[\"“])",
            p,
        )
        merged: list[str] = []
        for cand in candidates:
            piece = cand.strip()
            if not piece:
                continue
            if merged and _ABBREV_RE.search(merged[-1]):
                merged[-1] = f"{merged[-1]} {piece}"
            else:
                merged.append(piece)
        for sent in merged:
            words = re.findall(r"[A-Za-zÀ-ỹ]{2,}", sent)
            if len(words) >= 3:
                sentences.append(sent)
    return sentences


# ---------------------------------------------------------------------------
# Bộ dịch cây XML OMML -> biểu thức toán học chuẩn hóa
# ---------------------------------------------------------------------------


def _local_tag(elem: etree._Element) -> str:
    tag = elem.tag
    if not isinstance(tag, str):
        return ""
    return tag.split("}", 1)[1] if "}" in tag else tag


def omml_to_text(node: etree._Element, parent_tag: str = "") -> str:
    """Chuyển đệ quy cây OMML (<m:oMath>) thành chuỗi toán rõ ràng (phân số, chỉ số, ma trận, căn)."""
    tag = _local_tag(node)
    if tag == "t":
        return normalize_math_unicode(node.text or "").replace("\u2212", "-")
    if tag.endswith("Pr") or tag in ("ctrlPr", "pPr", "argPr"):
        return ""
    if tag == "r":
        return "".join(omml_to_text(ch, tag) for ch in node)
    if tag == "f":
        num_el = node.find(f"{M}num")
        den_el = node.find(f"{M}den")
        num = omml_to_text(num_el, tag).strip() if num_el is not None else ""
        den = omml_to_text(den_el, tag).strip() if den_el is not None else ""
        return f"({num})/({den})" if den else num
    if tag == "sSub":
        e_el, sub_el = node.find(f"{M}e"), node.find(f"{M}sub")
        base = omml_to_text(e_el, tag).strip() if e_el is not None else ""
        sub = omml_to_text(sub_el, tag).strip() if sub_el is not None else ""
        return f"{base}_{sub}" if sub else base
    if tag == "sSup":
        e_el, sup_el = node.find(f"{M}e"), node.find(f"{M}sup")
        base = omml_to_text(e_el, tag).strip() if e_el is not None else ""
        sup = omml_to_text(sup_el, tag).strip() if sup_el is not None else ""
        return f"{base}^{sup}" if sup else base
    if tag == "sSubSup":
        e_el, sub_el, sup_el = node.find(f"{M}e"), node.find(f"{M}sub"), node.find(f"{M}sup")
        base = omml_to_text(e_el, tag).strip() if e_el is not None else ""
        sub = omml_to_text(sub_el, tag).strip() if sub_el is not None else ""
        sup = omml_to_text(sup_el, tag).strip() if sup_el is not None else ""
        res = base
        if sub:
            res += f"_{sub}"
        if sup:
            res += f"^{sup}"
        return res
    if tag == "d":
        dPr = node.find(f"{M}dPr")
        beg, end, sep = "(", ")", "|"
        if dPr is not None:
            for attr_tag, default_val in (("begChr", "("), ("endChr", ")"), ("sepChr", "|")):
                el = dPr.find(f"{M}{attr_tag}")
                if el is not None:
                    val = el.get(f"{M}val", default_val)
                    if attr_tag == "begChr":
                        beg = val
                    elif attr_tag == "endChr":
                        end = val
                    else:
                        sep = val
        elems = [omml_to_text(e, tag).strip() for e in node.findall(f"{M}e")]
        inner = f" {sep} ".join(elems) if len(elems) > 1 else (elems[0] if elems else "")
        return f"{beg}{inner}{end}"
    if tag == "m":
        rows = [
            ", ".join(omml_to_text(e, tag).strip() for e in mr.findall(f"{M}e"))
            for mr in node.findall(f"{M}mr")
        ]
        mat = "; ".join(rows)
        return mat if parent_tag in ("d", "e", "lim") else f"[{mat}]"
    if tag == "rad":
        e_el = node.find(f"{M}e")
        body = omml_to_text(e_el, tag).strip() if e_el is not None else ""
        return f"sqrt({body})"
    if tag == "limUpp":
        e_el, lim_el = node.find(f"{M}e"), node.find(f"{M}lim")
        base = omml_to_text(e_el, tag).strip() if e_el is not None else ""
        lim = omml_to_text(lim_el, tag).strip() if lim_el is not None else ""
        return f"{base} [{lim}] " if lim else base
    if tag == "eqArr":
        return "; ".join(omml_to_text(e, tag).strip() for e in node.findall(f"{M}e"))
    return "".join(omml_to_text(ch, tag) for ch in node)


# ---------------------------------------------------------------------------
# Kiểm tra toàn vẹn đọc PDF 3 tín hiệu (cross-platform Windows/Linux)
# ---------------------------------------------------------------------------


def verify_pdf_read_integrity(pdf_path: str | Path) -> dict[str, Any]:
    """Kiểm tra toàn vẹn đọc PDF bằng 3 tín hiệu độc lập (cross-platform, không dùng POSIX dirfd).

    Lấy cảm hứng từ ARS `pdf_read_preflight.py`: đối chiếu 3 nguồn độc lập để phát hiện
    PDF bị hỏng bảng xref hoặc cắt xén trang âm thầm trước khi tin cậy số trang/trích đoạn:
    1. `declared_page_count`: giá trị `/Count` khai báo tại nút `/Pages` gốc trong cấu trúc PDF.
    2. `enumerated_page_count`: đếm đệ quy các lá `/Type /Page` từ `/Root -> /Pages -> /Kids`
       có kiểm soát chống chu trình (cycle guard) và giới hạn nút (`node_budget=50_000`).
    3. `reader_page_count`: số trang `len(doc)` mà PyMuPDF mở đọc thực tế.
    """
    p = Path(pdf_path)
    result: dict[str, Any] = {
        "verdict": "UNAVAILABLE",
        "declared_page_count": None,
        "enumerated_page_count": None,
        "reader_page_count": None,
        "warnings": [],
    }
    if not p.is_file():
        result["warnings"].append(f"Không tìm thấy tệp PDF: {p.name}")
        return result

    try:
        with fitz.open(str(p)) as doc:
            if doc.is_encrypted and not doc.authenticate(""):
                result["warnings"].append("PDF đang được mã hóa bằng mật khẩu.")
                return result

            reader_count = len(doc)
            result["reader_page_count"] = reader_count

            # Tín hiệu 1 & 2: Đọc trực tiếp cây `/Catalog -> /Pages` qua bảng xref của PyMuPDF
            catalog_xref = doc.pdf_catalog()
            pages_ref = doc.xref_get_key(catalog_xref, "Pages")
            if pages_ref[0] != "xref":
                result["warnings"].append("Không tìm thấy khóa /Pages dạng tham chiếu xref trong PDF Catalog.")
                return result

            root_pages_xref = int(pages_ref[1].split()[0])
            count_key = doc.xref_get_key(root_pages_xref, "Count")
            if count_key[0] == "int":
                result["declared_page_count"] = int(count_key[1])
            else:
                result["warnings"].append("Thiếu giá trị nguyên /Count ở nút /Pages gốc.")

            # Duyệt cây /Kids chống chu trình để đếm số lá /Type /Page thực sự
            visited: set[int] = set()
            stack: list[int] = [root_pages_xref]
            leaf_pages = 0
            nodes_visited = 0
            node_budget = 50_000
            cycle_detected = False

            while stack:
                xref = stack.pop()
                if xref in visited:
                    cycle_detected = True
                    continue
                visited.add(xref)
                nodes_visited += 1
                if nodes_visited > node_budget:
                    result["warnings"].append("Vượt ngưỡng nút cây trang PDF (node_budget=50000).")
                    return result

                type_key = doc.xref_get_key(xref, "Type")
                type_val = (type_key[1] or "").strip()
                if type_val == "/Page":
                    leaf_pages += 1
                    continue

                kids_key = doc.xref_get_key(xref, "Kids")
                if kids_key[0] == "array":
                    child_xrefs = [int(m) for m in re.findall(r"(\d+)\s+0\s+R", kids_key[1])]
                    stack.extend(reversed(child_xrefs))
                elif kids_key[0] == "xref":
                    arr_xref = int(kids_key[1].split()[0])
                    arr_obj = doc.xref_object(arr_xref, compressed=False)
                    child_xrefs = [int(m) for m in re.findall(r"(\d+)\s+0\s+R", arr_obj)]
                    stack.extend(reversed(child_xrefs))

            result["enumerated_page_count"] = leaf_pages
            if cycle_detected:
                result["warnings"].append("Phát hiện chu trình tham chiếu trong cây /Pages -> /Kids.")

            # Kiểm tra đối chiếu 3 tín hiệu
            decl = result["declared_page_count"]
            enum_c = result["enumerated_page_count"]
            if decl is None or enum_c is None:
                result["verdict"] = "UNAVAILABLE"
            elif decl == enum_c == reader_count and reader_count > 0 and not result["warnings"]:
                result["verdict"] = "PASS"
            else:
                result["verdict"] = "FAIL"
                if not (decl == enum_c == reader_count):
                    result["warnings"].append(
                        f"Lệch số trang PDF giữa 3 tín hiệu: declared={decl}, enumerated={enum_c}, reader={reader_count}."
                    )
    except Exception as exc:
        result["warnings"].append(f"Lỗi đọc cấu trúc PDF: {exc}")
        result["verdict"] = "UNAVAILABLE"

    return result


# ---------------------------------------------------------------------------
# Quét thủ thuật gian lận lách kiểm tra (chữ ẩn, zero-width, homoglyph)
# ---------------------------------------------------------------------------


def _scan_text_evasion(text: str) -> list[dict[str, Any]]:
    """Phát hiện ký tự zero-width và homoglyph Cyrillic/Hy Lạp trộn vào từ Latin/tiếng Việt."""
    alerts: list[dict[str, Any]] = []
    if not text:
        return alerts

    # 1. Đếm ký tự zero-width (bỏ qua 1 BOM hợp lệ ở vị trí byte 0 của tệp text)
    body = text[1:] if text.startswith("\ufeff") else text
    zw_counts: dict[str, int] = {}
    for ch, label in _ZERO_WIDTH_CHARS.items():
        cnt = body.count(ch)
        if cnt > 0:
            zw_counts[label] = cnt
    if zw_counts:
        total_zw = sum(zw_counts.values())
        alerts.append(
            {
                "type": "zero_width_characters",
                "severity": "high" if total_zw >= 3 else "moderate",
                "count": total_zw,
                "detail_vi": (
                    f"Phát hiện {total_zw} ký tự độ rộng bằng không ({', '.join(f'{k}: {v}' for k, v in zw_counts.items())}) "
                    "có thể gây ngắt từ bất thường khi kiểm tra đạo văn."
                ),
            }
        )

    # 2. Quét từ trộn chữ cái Latin/Việt với homoglyph Cyrillic/Hy Lạp
    mixed_words: list[str] = []
    homoglyph_kinds: set[str] = set()
    for word in re.findall(r"\S+", body):
        has_latin = bool(re.search(r"[A-Za-zÀ-ỹ]", word))
        if not has_latin:
            continue
        bad_chars = [ch for ch in word if ch in _HOMOGLYPH_CONFUSABLES]
        if bad_chars:
            mixed_words.append(word[:40])
            for ch in bad_chars:
                homoglyph_kinds.add(_HOMOGLYPH_CONFUSABLES[ch])
    if mixed_words:
        alerts.append(
            {
                "type": "homoglyph_substitution",
                "severity": "critical",
                "count": len(mixed_words),
                "samples": mixed_words[:8],
                "detail_vi": (
                    f"Phát hiện {len(mixed_words)} từ trộn ký tự đồng hình khác bảng mã "
                    f"({', '.join(sorted(homoglyph_kinds)[:4])}) vào chữ cái Latin/tiếng Việt — dấu hiệu điển hình của thủ thuật lách kiểm tra đạo văn."
                ),
            }
        )

    return alerts


def _is_near_white_hex(hex_color: str) -> bool:
    """Kiểm tra mã màu hex 6 ký tự có phải màu trắng hoặc gần trắng trên nền giấy trắng hay không."""
    c = (hex_color or "").strip().lstrip("#").upper()
    if len(c) != 6 or not all(ch in "0123456789ABCDEF" for ch in c):
        return False
    r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
    return r >= 245 and g >= 245 and b >= 245


# ---------------------------------------------------------------------------
# Phân đoạn tài liệu thành các sections chuẩn hóa
# ---------------------------------------------------------------------------


def _segment_blocks_into_sections(blocks: list[dict[str, Any]]) -> tuple[dict[str, dict[str, Any]], str, list[str]]:
    """Nhóm các khối nội dung theo chương/mục/bài tập và tách sạch văn xuôi thân bài (`clean_prose`)."""
    sections: dict[str, dict[str, Any]] = {}
    current_key = "0_intro"
    current_title = "Phần mở đầu"
    in_toc = False
    in_refs = False
    prose_lines: list[str] = []
    all_block_seq: list[str] = []

    def _ensure_sec(key: str, title: str) -> dict[str, Any]:
        if key not in sections:
            sections[key] = {
                "key": key,
                "title": title,
                "raw_lines": [],
                "prose_lines": [],
                "block_sequence": [],
                "equation_count": 0,
                "has_callout_box": False,
                "subheading_pattern": [],
            }
        return sections[key]

    sec_idx = 0
    for blk in blocks:
        kind = str(blk.get("kind") or "P").upper()
        text = str(blk.get("text") or "").strip()
        prose = str(blk.get("prose_text") if blk.get("prose_text") is not None else text).strip()
        if not text and kind not in ("EQ", "TBL", "FIG"):
            continue

        if _TOC_SECTION_RE.match(text):
            in_toc = True
            in_refs = False
            continue
        if _REF_SECTION_RE.match(text):
            in_refs = True
            in_toc = False
            continue

        # Khi gặp tiêu đề chương/mục mới thì thoát chế độ Mục lục
        if kind == "H" or (len(text) <= 140 and _SECTION_HEADING_RE.match(text) and not text.endswith(".")):
            if in_toc and not _TOC_SECTION_RE.match(text):
                in_toc = False
            if not in_refs:
                sec_idx += 1
                current_key = f"{sec_idx}_{re.sub(r'[^a-z0-9]+', '_', normalize_for_shingling(text)[:32]).strip('_') or 'sec'}"
                current_title = text[:120]
                _ensure_sec(current_key, current_title)

        if in_toc or in_refs:
            continue

        sec = _ensure_sec(current_key, current_title)
        sec["block_sequence"].append(kind)
        all_block_seq.append(kind)
        if blk.get("is_callout"):
            sec["has_callout_box"] = True
        if kind == "EQ":
            sec["equation_count"] += 1
        if text:
            sec["raw_lines"].append(text)
            if kind == "H":
                sec["subheading_pattern"].append(text[:60])
        if kind not in ("EQ", "TBL", "FIG", "CODE") and prose:
            alpha_cnt = sum(1 for ch in prose if ch.isalpha())
            if alpha_cnt >= 4:
                sec["prose_lines"].append(prose)
                prose_lines.append(prose)

    # Hoàn thiện văn bản từng section
    final_sections: dict[str, dict[str, Any]] = {}
    for k, sec in sections.items():
        raw_t = "\n".join(sec["raw_lines"])
        prose_t = "\n".join(sec["prose_lines"])
        if not raw_t.strip() and sec["equation_count"] == 0:
            continue
        final_sections[k] = {
            "key": k,
            "title": sec["title"],
            "raw_text": raw_t,
            "clean_prose": prose_t,
            "sentences": split_sentences_bilingual(prose_t),
            "block_sequence": sec["block_sequence"],
            "equation_count": sec["equation_count"],
            "has_callout_box": sec["has_callout_box"],
            "subheading_pattern": sec["subheading_pattern"],
        }

    return final_sections, "\n".join(prose_lines), all_block_seq


# ---------------------------------------------------------------------------
# Bộ đọc từng định dạng: DOCX / PDF / Markdown-Text
# ---------------------------------------------------------------------------


def _extract_docx_paragraph(p: etree._Element) -> tuple[str, str, int, list[dict[str, Any]], bool]:
    """Đọc một đoạn `<w:p>` trả về `(full_text, prose_only, omml_count, evasion_hits, is_callout)`."""
    full_parts: list[str] = []
    prose_parts: list[str] = []
    omml_count = 0
    hidden_runs = 0
    tiny_runs = 0

    # Kiểm tra hộp callout (đoạn có shading màu nền hoặc viền trái)
    pPr = p.find(f"{W}pPr")
    is_callout = False
    if pPr is not None:
        shd = pPr.find(f"{W}shd")
        pBdr = pPr.find(f"{W}pBdr")
        if shd is not None and (shd.get(f"{W}fill") or "").upper() not in ("", "AUTO", "FFFFFF"):
            is_callout = True
        elif pBdr is not None and pBdr.find(f"{W}left") is not None:
            is_callout = True

    for child in p:
        ltag = _local_tag(child)
        if ltag in ("oMath", "oMathPara"):
            omml_count += 1
            eq_txt = omml_to_text(child).strip()
            if eq_txt:
                full_parts.append(f" {eq_txt} ")
                prose_parts.append(" [MATH] ")
        elif ltag in ("r", "hyperlink"):
            runs = [child] if ltag == "r" else child.findall(f".//{W}r")
            for r in runs:
                txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
                if not txt:
                    continue
                rPr = r.find(f"{W}rPr")
                is_hidden = False
                if rPr is not None:
                    # Phát hiện chữ ẩn trắng/gần trắng (bỏ qua nếu nền đoạn đậm)
                    col = rPr.find(f"{W}color")
                    if col is not None and _is_near_white_hex(col.get(f"{W}val", "")) and not is_callout:
                        if txt.strip():
                            hidden_runs += 1
                            is_hidden = True
                    sz = rPr.find(f"{W}sz")
                    if sz is not None:
                        try:
                            if int(sz.get(f"{W}val", "24")) <= 4 and txt.strip():  # <= 2pt
                                tiny_runs += 1
                                is_hidden = True
                        except ValueError:
                            pass
                    if rPr.find(f"{W}vanish") is not None and txt.strip():
                        hidden_runs += 1
                        is_hidden = True
                full_parts.append(txt)
                if not is_hidden:
                    prose_parts.append(txt)

    evasion_hits: list[dict[str, Any]] = []
    if hidden_runs > 0:
        evasion_hits.append(
            {
                "type": "hidden_white_or_vanish_text",
                "severity": "critical",
                "count": hidden_runs,
                "detail_vi": f"Phát hiện {hidden_runs} cụm chữ màu trắng hoặc thuộc tính ẩn (w:vanish) trong tệp Word.",
            }
        )
    if tiny_runs > 0:
        evasion_hits.append(
            {
                "type": "micro_font_text",
                "severity": "high",
                "count": tiny_runs,
                "detail_vi": f"Phát hiện {tiny_runs} cụm chữ cỡ siêu nhỏ (<= 2pt) bất thường trong tệp Word.",
            }
        )

    full_text = re.sub(r"\s+", " ", "".join(full_parts)).strip()
    prose_only = re.sub(r"\s+", " ", "".join(prose_parts)).strip()
    return full_text, prose_only, omml_count, evasion_hits, is_callout


def _parse_docx_file(file_path: Path) -> dict[str, Any]:
    """Đọc cấu trúc, văn bản, OMML và giám định pháp y OOXML cho tệp `.docx` / `.dotx`."""
    blocks: list[dict[str, Any]] = []
    raw_lines: list[str] = []
    evasion_alerts: list[dict[str, Any]] = []
    forensic_flags: list[dict[str, Any]] = []

    rsid_counter: collections.Counter[str] = collections.Counter()
    body_paras_total = 0
    body_paras_without_rsid = 0
    omml_runs_without_rsid = 0
    leftover_artifacts: list[str] = []
    cjk_fonts_found: set[str] = set()
    author = ""
    creator_tool = "Microsoft Word / OOXML"
    total_edit_minutes: int | None = None
    unicode_math_in_prose = 0
    omml_total = 0

    with zipfile.ZipFile(file_path, "r") as zf:
        names = zf.namelist()
        # Quét rác kế thừa template (customXml, ZOTERO_PREF)
        for n in names:
            low = n.lower()
            if low.startswith("customxml/"):
                leftover_artifacts.append(n)
            elif low == "docprops/custom.xml":
                raw_custom = zf.read(n).decode("utf-8", errors="ignore")
                if "zotero" in raw_custom.lower() or len(raw_custom) > 120:
                    leftover_artifacts.append("docProps/custom.xml")

        # Đọc core.xml & app.xml
        if "docProps/core.xml" in names:
            core_root = etree.fromstring(zf.read("docProps/core.xml"))
            cr = core_root.find(f"{{{DC_NS}}}creator")
            if cr is not None and cr.text:
                author = cr.text.strip()
        if "docProps/app.xml" in names:
            app_root = etree.fromstring(zf.read("docProps/app.xml"))
            tt = app_root.find(f"{{{EP_NS}}}TotalTime")
            if tt is not None and tt.text and tt.text.strip().isdigit():
                total_edit_minutes = int(tt.text.strip())
            app_name = app_root.find(f"{{{EP_NS}}}Application")
            if app_name is not None and app_name.text:
                creator_tool = app_name.text.strip()

        # Quét font CJK fallback trong fontTable.xml
        if "word/fontTable.xml" in names:
            ft_root = etree.fromstring(zf.read("word/fontTable.xml"))
            for f_el in ft_root.findall(f"{W}font"):
                fn = (f_el.get(f"{W}name") or "").strip()
                if any(pat in fn.lower() for pat in _UNEXPECTED_CJK_FONTS):
                    cjk_fonts_found.add(fn)

        # Đọc word/document.xml
        doc_root = etree.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(f"{W}body")
        if body is not None:
            for child in body:
                ltag = _local_tag(child)
                if ltag == "p":
                    full_text, prose_only, om_cnt, ev_hits, is_callout = _extract_docx_paragraph(child)
                    omml_total += om_cnt
                    evasion_alerts.extend(ev_hits)

                    if full_text or om_cnt > 0:
                        body_paras_total += 1
                        rsid = child.get(f"{W}rsidR") or ""
                        if rsid:
                            rsid_counter[rsid] += 1
                        else:
                            body_paras_without_rsid += 1
                            if om_cnt > 0:
                                omml_runs_without_rsid += om_cnt

                    pStyle = child.find(f"{W}pPr/{W}pStyle")
                    style_val = (pStyle.get(f"{W}val") or "") if pStyle is not None else ""
                    has_drawing = child.find(f".//{W}drawing") is not None

                    if has_drawing and not full_text:
                        blocks.append({"kind": "FIG", "text": "[FIGURE]", "prose_text": ""})
                        continue
                    if om_cnt > 0 and not prose_only.replace("[MATH]", "").strip():
                        blocks.append({"kind": "EQ", "text": full_text, "prose_text": ""})
                        raw_lines.append(full_text)
                        continue
                    if not full_text:
                        continue

                    # Nhận diện loại khối (H / LIST / CODE / P)
                    rFonts_first = child.find(f".//{W}rPr/{W}rFonts")
                    font_first = (
                        (rFonts_first.get(f"{W}ascii") or "").lower()
                        if rFonts_first is not None
                        else ""
                    )
                    if re.match(r"^Heading\s*[1-6]$", style_val, re.I):
                        kind = "H"
                    elif any(mf in font_first for mf in ("consolas", "courier", "jetbrains", "fira code")):
                        kind = "CODE"
                    elif child.find(f"{W}pPr/{W}numPr") is not None:
                        kind = "LIST"
                    else:
                        kind = "P"

                    unicode_math_in_prose += sum(1 for ch in prose_only if ch in _PROSE_UNICODE_MATH_CHARS)
                    blocks.append(
                        {
                            "kind": kind,
                            "text": full_text,
                            "prose_text": prose_only,
                            "is_callout": is_callout,
                        }
                    )
                    raw_lines.append(full_text)

                elif ltag == "tbl":
                    rows = child.findall(f"{W}tr")
                    tcs_row0 = rows[0].findall(f"{W}tc") if rows else []
                    is_single_cell = len(rows) == 1 and len(tcs_row0) == 1
                    tbl_is_callout = False
                    if is_single_cell:
                        # Bảng 1x1 không phải khung code monospace nhưng có nền tô màu hoặc viền trái nổi bật là hộp Callout
                        first_rf = child.find(f".//{W}rPr/{W}rFonts")
                        first_font = ((first_rf.get(f"{W}ascii") or "").lower() if first_rf is not None else "")
                        is_mono = any(mf in first_font for mf in ("consolas", "courier", "jetbrains", "fira code"))
                        if not is_mono:
                            for shd in child.findall(f".//{W}shd"):
                                fill_val = (shd.get(f"{W}fill") or "").upper()
                                if fill_val not in ("", "AUTO", "FFFFFF"):
                                    tbl_is_callout = True
                                    break
                            if not tbl_is_callout:
                                left_bdrs = [
                                    b for b in child.findall(f".//{W}left")
                                    if (b.get(f"{W}val") or "none").lower() not in ("none", "nil", "")
                                ]
                                right_bdrs = [
                                    b for b in child.findall(f".//{W}right")
                                    if (b.get(f"{W}val") or "none").lower() not in ("none", "nil", "")
                                ]
                                if left_bdrs and not right_bdrs:
                                    tbl_is_callout = True

                    tbl_texts: list[str] = []
                    for p_el in child.findall(f".//{W}p"):
                        ft, _, om_cnt, ev_hits, p_callout = _extract_docx_paragraph(p_el)
                        omml_total += om_cnt
                        evasion_alerts.extend(ev_hits)
                        if p_callout and is_single_cell:
                            tbl_is_callout = True
                        if ft:
                            tbl_texts.append(ft)
                    joined = " | ".join(tbl_texts)
                    if joined:
                        blocks.append(
                            {
                                "kind": "TBL",
                                "text": joined,
                                "prose_text": "",
                                "is_callout": tbl_is_callout,
                            }
                        )
                        raw_lines.append(joined)

    raw_text = "\n".join(raw_lines)
    evasion_alerts.extend(_scan_text_evasion(raw_text))
    sections, clean_prose, block_seq = _segment_blocks_into_sections(blocks)
    words = tokenize_words_unicode(raw_text)

    # Tính điểm pháp y OOXML trung thực
    unique_rsid = len(rsid_counter)
    dominant_rsid, bulk_cnt = rsid_counter.most_common(1)[0] if rsid_counter else ("", 0)
    prog_ratio = 0.0
    if body_paras_total > 0:
        no_rsid_ratio = body_paras_without_rsid / body_paras_total
        bulk_ratio = (bulk_cnt / body_paras_total) if (unique_rsid <= 2 and body_paras_total >= 15) else 0.0
        prog_ratio = max(no_rsid_ratio, bulk_ratio)

    meta_risk = 0.0
    if prog_ratio >= 0.70:
        meta_risk += 45.0
        forensic_flags.append(
            {
                "severity": "high",
                "code": "ooxml_programmatic_rsid",
                "message_vi": f"{prog_ratio:.0%} đoạn thiếu w:rsidR hoặc đóng dấu đồng loạt 1 phiên chỉnh sửa.",
            }
        )
    elif prog_ratio >= 0.35:
        meta_risk += 22.0

    if total_edit_minutes is not None and total_edit_minutes <= 2 and len(words) >= 400:
        meta_risk += 25.0
        forensic_flags.append(
            {
                "severity": "high",
                "code": "low_total_edit_time",
                "message_vi": f"TotalTime = {total_edit_minutes} phút quá thấp so với dung lượng {len(words)} từ.",
            }
        )
    if leftover_artifacts:
        meta_risk += min(18.0, len(leftover_artifacts) * 6.0)
        forensic_flags.append(
            {
                "severity": "moderate",
                "code": "leftover_template_xml",
                "message_vi": f"Còn sót {len(leftover_artifacts)} mục customXml/custom.xml từ mẫu cũ.",
            }
        )
    if cjk_fonts_found:
        meta_risk += 12.0
        forensic_flags.append(
            {
                "severity": "moderate",
                "code": "cjk_fallback_font",
                "message_vi": f"Phát hiện font CJK fallback trong tài liệu: {', '.join(sorted(cjk_fonts_found))}.",
            }
        )
    if author.lower() in _GENERIC_AUTHORS or not author:
        meta_risk += 8.0
        forensic_flags.append(
            {
                "severity": "low",
                "code": "generic_or_empty_author",
                "message_vi": f"Trường Author trống hoặc tên máy mặc định ({author or 'trống'}).",
            }
        )

    # Gộp cảnh báo gian lận cùng loại để báo cáo gọn rõ
    evasion_summary = _merge_evasion_alerts(evasion_alerts)

    return {
        "file_path": str(file_path.resolve()),
        "file_name": file_path.name,
        "file_type": "docx",
        "sha256": _compute_sha256_file(file_path),
        "language": detect_language(clean_prose or raw_text),
        "word_count": len(words),
        "raw_text": raw_text,
        "clean_prose": clean_prose,
        "sentences": split_sentences_bilingual(clean_prose),
        "paragraphs": [ln for ln in clean_prose.splitlines() if ln.strip()],
        "block_sequence": block_seq,
        "sections": sections,
        "omml_stats": {
            "omml_total": omml_total,
            "unicode_math_symbols_in_prose": unicode_math_in_prose,
        },
        "forensic_metadata": {
            "author": author,
            "creator_tool": creator_tool,
            "producer_tool": "OOXML Package",
            "total_edit_minutes": total_edit_minutes,
            "unique_rsid_count": unique_rsid,
            "dominant_rsid": dominant_rsid,
            "body_paras_total": body_paras_total,
            "body_paras_without_rsid": body_paras_without_rsid,
            "omml_runs_without_rsid": omml_runs_without_rsid,
            "programmatic_generation_ratio": round(prog_ratio, 3),
            "is_programmatically_built": prog_ratio >= 0.70,
            "leftover_artifacts": leftover_artifacts,
            "cjk_fonts": sorted(cjk_fonts_found),
            "metadata_risk_score": round(min(100.0, meta_risk), 2),
            "flags": forensic_flags,
        },
        "evasion_alerts": evasion_summary,
    }


def _parse_pdf_file(file_path: Path) -> dict[str, Any]:
    """Đọc văn bản, metadata, font, 3 tín hiệu toàn vẹn trang và quét chữ ẩn cho tệp `.pdf`."""
    blocks: list[dict[str, Any]] = []
    raw_lines: list[str] = []
    evasion_alerts: list[dict[str, Any]] = []
    forensic_flags: list[dict[str, Any]] = []
    cjk_fonts_found: set[str] = set()
    white_spans = 0
    tiny_spans = 0
    unicode_math_in_prose = 0

    pdf_integrity = verify_pdf_read_integrity(file_path)
    if pdf_integrity["verdict"] != "PASS":
        forensic_flags.append(
            {
                "severity": "high" if pdf_integrity["verdict"] == "FAIL" else "moderate",
                "code": "pdf_read_integrity",
                "message_vi": "; ".join(pdf_integrity["warnings"]) or "Không xác nhận được toàn vẹn 3 tín hiệu trang PDF.",
            }
        )

    with fitz.open(str(file_path)) as doc:
        meta = doc.metadata or {}
        author = (meta.get("author") or "").strip()
        creator = (meta.get("creator") or "").strip()
        producer = (meta.get("producer") or "").strip()
        page_count = len(doc)

        for page in doc:
            for font_info in page.get_fonts(full=True):
                fn = (font_info[3] or "").strip()
                if any(pat in fn.lower() for pat in _UNEXPECTED_CJK_FONTS):
                    cjk_fonts_found.add(fn)

            pdict = page.get_text("dict")
            for b in pdict.get("blocks", []):
                if b.get("type") == 1:
                    blocks.append({"kind": "FIG", "text": "[FIGURE]", "prose_text": ""})
                    continue
                for line in b.get("lines", []):
                    span_texts: list[str] = []
                    visible_texts: list[str] = []
                    is_math_font = False
                    for sp in line.get("spans", []):
                        stxt = sp.get("text") or ""
                        if not stxt:
                            continue
                        span_texts.append(stxt)
                        font_low = (sp.get("font") or "").lower()
                        if "cambriamath" in font_low or "cmmi" in font_low or "stix" in font_low:
                            is_math_font = True
                        color_int = int(sp.get("color", 0))
                        r, g, b_col = (color_int >> 16) & 255, (color_int >> 8) & 255, color_int & 255
                        size_pt = float(sp.get("size", 12.0))
                        if stxt.strip() and r >= 245 and g >= 245 and b_col >= 245:
                            white_spans += 1
                        elif stxt.strip() and size_pt <= 2.2:
                            tiny_spans += 1
                        else:
                            visible_texts.append(stxt)
                    full_ln = re.sub(r"\s+", " ", "".join(span_texts)).strip()
                    vis_ln = re.sub(r"\s+", " ", "".join(visible_texts)).strip()
                    if not full_ln:
                        continue
                    raw_lines.append(full_ln)
                    # Dòng thuần công thức toán tách riêng khỏi văn xuôi
                    alpha_cnt = sum(1 for ch in vis_ln if ch.isalpha())
                    if is_math_font and alpha_cnt < 4:
                        blocks.append({"kind": "EQ", "text": full_ln, "prose_text": ""})
                    else:
                        unicode_math_in_prose += sum(1 for ch in vis_ln if ch in _PROSE_UNICODE_MATH_CHARS)
                        blocks.append({"kind": "P", "text": full_ln, "prose_text": vis_ln})

    if white_spans > 0:
        evasion_alerts.append(
            {
                "type": "hidden_white_or_vanish_text",
                "severity": "critical",
                "count": white_spans,
                "detail_vi": f"Phát hiện {white_spans} đoạn chữ màu trắng trên nền PDF.",
            }
        )
    if tiny_spans > 0:
        evasion_alerts.append(
            {
                "type": "micro_font_text",
                "severity": "high",
                "count": tiny_spans,
                "detail_vi": f"Phát hiện {tiny_spans} đoạn chữ cỡ siêu nhỏ (<= 2.2pt) trong PDF.",
            }
        )

    raw_text = "\n".join(raw_lines)
    evasion_alerts.extend(_scan_text_evasion(raw_text))
    sections, clean_prose, block_seq = _segment_blocks_into_sections(blocks)
    words = tokenize_words_unicode(raw_text)

    # Điểm pháp y PDF trung thực (tuyệt đối không giả lập điểm w:rsidR của DOCX)
    meta_risk = 0.0
    if not author or author.lower() in _GENERIC_AUTHORS:
        meta_risk += 10.0
        forensic_flags.append(
            {
                "severity": "low",
                "code": "pdf_author_missing_or_generic",
                "message_vi": f"Trường /Author của PDF đang trống hoặc chung chung ({author or 'trống'}).",
            }
        )
    cp_low = f"{creator} {producer}".lower()
    if any(tool in cp_low for tool in _PROGRAMMATIC_PDF_TOOLS):
        meta_risk += 24.0
        forensic_flags.append(
            {
                "severity": "moderate",
                "code": "pdf_programmatic_toolchain",
                "message_vi": f"PDF xuất bằng công cụ dòng lệnh/script ({creator or producer}).",
            }
        )
    if cjk_fonts_found:
        meta_risk += 16.0
        forensic_flags.append(
            {
                "severity": "moderate",
                "code": "cjk_fallback_font",
                "message_vi": f"PDF nhúng font CJK fallback bất thường: {', '.join(sorted(cjk_fonts_found))}.",
            }
        )
    if pdf_integrity["verdict"] == "FAIL":
        meta_risk += 20.0

    return {
        "file_path": str(file_path.resolve()),
        "file_name": file_path.name,
        "file_type": "pdf",
        "sha256": _compute_sha256_file(file_path),
        "page_count": page_count,
        "pdf_read_integrity": pdf_integrity,
        "language": detect_language(clean_prose or raw_text),
        "word_count": len(words),
        "raw_text": raw_text,
        "clean_prose": clean_prose,
        "sentences": split_sentences_bilingual(clean_prose),
        "paragraphs": [ln for ln in unwrap_pdf_soft_lines(clean_prose.splitlines()) if ln.strip()],
        "block_sequence": block_seq,
        "sections": sections,
        "omml_stats": {
            "omml_total": 0,
            "unicode_math_symbols_in_prose": unicode_math_in_prose,
        },
        "forensic_metadata": {
            "author": author,
            "creator_tool": creator or "Không rõ",
            "producer_tool": producer or "Không rõ",
            "total_edit_minutes": None,
            "unique_rsid_count": 0,
            "programmatic_generation_ratio": 0.0,
            "is_programmatically_built": False,
            "leftover_artifacts": [],
            "cjk_fonts": sorted(cjk_fonts_found),
            "metadata_risk_score": round(min(100.0, meta_risk), 2),
            "flags": forensic_flags,
        },
        "evasion_alerts": _merge_evasion_alerts(evasion_alerts),
    }


def parse_text_content(text: str, name: str = "inline_text.md") -> dict[str, Any]:
    """Đọc trực tiếp chuỗi văn bản/Markdown (hữu ích cho API, kiểm thử và bản thảo `.md`)."""
    blocks: list[dict[str, Any]] = []
    in_code = False
    unicode_math_in_prose = 0
    for raw_ln in text.splitlines():
        stripped = raw_ln.strip()
        if stripped.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            blocks.append({"kind": "CODE", "text": stripped, "prose_text": ""})
            continue
        if not stripped:
            continue
        if stripped.startswith("#"):
            blocks.append({"kind": "H", "text": stripped.lstrip("# ").strip(), "prose_text": ""})
        elif stripped.startswith("$$") and stripped.endswith("$$"):
            blocks.append({"kind": "EQ", "text": stripped, "prose_text": ""})
        elif stripped.startswith("|") and stripped.endswith("|"):
            blocks.append({"kind": "TBL", "text": stripped, "prose_text": ""})
        elif re.match(r"^[-*+]\s+", stripped):
            clean = re.sub(r"^[-*+]\s+", "", stripped)
            unicode_math_in_prose += sum(1 for ch in clean if ch in _PROSE_UNICODE_MATH_CHARS)
            blocks.append({"kind": "LIST", "text": clean, "prose_text": clean})
        else:
            unicode_math_in_prose += sum(1 for ch in stripped if ch in _PROSE_UNICODE_MATH_CHARS)
            blocks.append({"kind": "P", "text": stripped, "prose_text": stripped})

    sections, clean_prose, block_seq = _segment_blocks_into_sections(blocks)
    words = tokenize_words_unicode(text)
    evasion = _merge_evasion_alerts(_scan_text_evasion(text))

    return {
        "file_path": name,
        "file_name": Path(name).name,
        "file_type": "text",
        "sha256": _compute_sha256_bytes(text.encode("utf-8")),
        "language": detect_language(clean_prose or text),
        "word_count": len(words),
        "raw_text": text,
        "clean_prose": clean_prose,
        "sentences": split_sentences_bilingual(clean_prose),
        "paragraphs": [p.strip() for p in re.split(r"\n\s*\n", clean_prose) if p.strip()],
        "block_sequence": block_seq,
        "sections": sections,
        "omml_stats": {"omml_total": 0, "unicode_math_symbols_in_prose": unicode_math_in_prose},
        "forensic_metadata": {
            "author": "",
            "creator_tool": "Plain Text / Markdown",
            "producer_tool": "Plain Text / Markdown",
            "total_edit_minutes": None,
            "unique_rsid_count": 0,
            "programmatic_generation_ratio": 0.0,
            "is_programmatically_built": False,
            "leftover_artifacts": [],
            "cjk_fonts": [],
            "metadata_risk_score": 0.0,
            "flags": [],
        },
        "evasion_alerts": evasion,
    }


def _merge_evasion_alerts(alerts: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Gộp các cảnh báo gian lận cùng `type` để báo cáo rõ ràng, không trùng dòng."""
    if not alerts:
        return []
    merged: dict[str, dict[str, Any]] = {}
    for item in alerts:
        t = str(item.get("type", "unknown"))
        if t not in merged:
            merged[t] = dict(item)
        else:
            merged[t]["count"] = int(merged[t].get("count", 0)) + int(item.get("count", 0))
            if "samples" in item:
                prev_s = list(merged[t].get("samples") or [])
                for s in item["samples"]:
                    if s not in prev_s and len(prev_s) < 8:
                        prev_s.append(s)
                merged[t]["samples"] = prev_s
    return list(merged.values())


def parse_document(file_path: str | Path) -> dict[str, Any]:
    """Hàm đầu vào thống nhất để đọc `.docx`, `.dotx`, `.pdf`, `.md` hoặc `.txt`."""
    p = Path(file_path)
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp tài liệu: {p}")
    ext = p.suffix.lower()
    if ext in (".docx", ".dotx"):
        return _parse_docx_file(p)
    if ext == ".pdf":
        return _parse_pdf_file(p)
    if ext in (".md", ".markdown", ".txt"):
        return parse_text_content(p.read_text(encoding="utf-8", errors="replace"), name=str(p.resolve()))
    raise ValueError(f"Định dạng tệp chưa hỗ trợ: {ext} (hỗ trợ: {', '.join(sorted(SUPPORTED_EXTENSIONS))})")


# ---------------------------------------------------------------------------
# Bộ tạo Whitelist động từ đề bài / mẫu báo cáo / rubric người dùng cung cấp
# ---------------------------------------------------------------------------


def build_reference_whitelist(paths: list[str | Path] | None = None) -> dict[str, Any]:
    """Tạo tập shingle nền (word 5-grams & char 25-grams) để trừ trùng lặp hợp lệ từ đề bài/biểu mẫu.

    Mặc định không hardcode đường dẫn cá nhân; nếu truyền đường dẫn thư mục sẽ quét toàn bộ
    tệp hợp lệ (`.docx`, `.dotx`, `.pdf`, `.md`, `.txt`) bên trong thư mục đó (bỏ qua tệp khóa `~$*`).
    """
    resolved_files: list[Path] = []
    seen: set[str] = set()

    for raw in paths or []:
        p = Path(raw)
        if p.is_dir():
            for child in sorted(p.iterdir()):
                if child.is_file() and not child.name.startswith("~$") and child.suffix.lower() in SUPPORTED_EXTENSIONS:
                    key = os.path.normcase(str(child.resolve()))
                    if key not in seen:
                        seen.add(key)
                        resolved_files.append(child)
        elif p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS:
            key = os.path.normcase(str(p.resolve()))
            if key not in seen:
                seen.add(key)
                resolved_files.append(p)

    word_5grams: set[str] = set()
    char_25grams: set[str] = set()
    shingle_sources: dict[str, str] = {}
    sources_meta: list[dict[str, Any]] = []

    for fp in resolved_files:
        try:
            parsed = parse_document(fp)
        except Exception as exc:
            logger.warning("Bỏ qua nguồn whitelist không đọc được %s: %s", fp.name, exc)
            continue

        norm = normalize_for_shingling(parsed.get("raw_text", ""))
        tokens = re.findall(r"[^\W_]+", norm, flags=re.UNICODE)
        w5: set[str] = set()
        if len(tokens) >= 5:
            for i in range(len(tokens) - 4):
                sh = " ".join(tokens[i : i + 5])
                w5.add(sh)
                shingle_sources.setdefault(sh, fp.name)
        c25: set[str] = set()
        if len(norm) >= 25:
            for i in range(len(norm) - 24):
                cg = norm[i : i + 25]
                c25.add(cg)
                shingle_sources.setdefault(cg, fp.name)

        word_5grams.update(w5)
        char_25grams.update(c25)
        sources_meta.append(
            {
                "name": fp.name,
                "word_count": len(tokens),
                "shingle_5gram_count": len(w5),
                "char_25gram_count": len(c25),
            }
        )

    return {
        "word_5grams": word_5grams,
        "char_25grams": char_25grams,
        "shingle_sources": shingle_sources,
        "sources": sources_meta,
    }
