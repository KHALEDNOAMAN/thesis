"""
ECMA-376 compliant native Word OMML (Office Math Markup Language) builder
for academic linear algebra reports rendered via Microsoft Word 16.0.
"""
from copy import deepcopy
import os
import re
import zipfile
from lxml import etree
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

M = f"{{{M_NS}}}"
W = f"{{{W_NS}}}"


def _m(tag, **attrs):
    el = etree.Element(f"{M}{tag}")
    for k, v in attrs.items():
        el.set(f"{M}{k}", str(v))
    return el


def _w(tag, **attrs):
    el = etree.Element(f"{W}{tag}")
    for k, v in attrs.items():
        el.set(f"{W}{k}", str(v))
    return el


def _append_children(parent, items, size_pt=12):
    if items is None:
        return parent
    if isinstance(items, etree._Element):
        # Always deepcopy if element already attached elsewhere so lxml never steals nodes
        parent.append(deepcopy(items) if items.getparent() is not None else items)
    elif isinstance(items, (str, int, float)):
        parent.append(m_expr(str(items), size_pt=size_pt))
    elif isinstance(items, (list, tuple)):
        for it in items:
            _append_children(parent, it, size_pt=size_pt)
    return parent


def _wrap_e(items, size_pt=12):
    e = _m("e")
    _append_children(e, items, size_pt=size_pt)
    return e


# Biểu thức nhận diện dấu trừ toán học (tránh gạch nối từ ghép giữa 2 chữ cái như Gauss-Jordan)
_OMML_MATH_MINUS_SPLIT_RE = re.compile(r"((?<![A-Za-zÀ-ỹ])[-−](?=\s*\d)|(?<=\s)[-−](?=\s)|^[-−]$)")


def _has_alpha_letter(text):
    """Kiểm tra chuỗi có chứa ít nhất một chữ cái hay không (dùng quyết định thẻ <m:nor/>)."""
    return any(ch.isalpha() for ch in (text or ""))


def m_r(text, style="i", size_pt=12, nor=False):
    """
    Create an OMML math run <m:r>.
    style: 'i' (italic math), 'p' (plain upright), 'b' (bold upright), 'bi' (bold italic).

    Vì sao chỉ gắn <m:nor/> khi run chứa chữ cái:
    Khi mở và lưu lại .docx bằng Microsoft Word, Word chuẩn hóa ký tự U+2212 (−) trong <m:t>
    về ASCII 0x2D (-). Nếu run thuần số/toán tử có <m:nor/>, Word sẽ hiển thị dấu trừ thành
    gạch nối ngắn (-). Bỏ <m:nor/> trên run không chứa chữ cái (nhưng vẫn giữ <m:nor/> cho toán
    tử chữ ISO 80000-2 như det, rank, sin, cos và đơn vị như ' A', ' Ω') giúp dấu trừ U+2212
    bền vững vĩnh viễn qua vô số phiên chỉnh sửa Word.
    """
    r = _m("r")
    rPr = _m("rPr")
    has_alpha = _has_alpha_letter(text)
    if (nor or style in ("p", "b")) and has_alpha:
        rPr.append(_m("nor"))
    if style != "i":
        rPr.append(_m("sty", val=style))
    r.append(rPr)

    wrPr = _w("rPr")
    wrPr.append(_w("rFonts", ascii="Cambria Math", hAnsi="Cambria Math", cs="Cambria Math"))
    sz = str(int(round(size_pt * 2)))
    wrPr.append(_w("sz", val=sz))
    wrPr.append(_w("szCs", val=sz))
    r.append(wrPr)

    t = _m("t")
    t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    r.append(t)
    return r


def m_t(text, size_pt=12):
    """Plain upright text/number/operator run inside OMML (tự giữ U+2212 bền vững qua Word)."""
    s = str(text)
    if not _has_alpha_letter(s):
        s = s.replace("-", "\u2212")
    return m_r(s, style="p", size_pt=size_pt, nor=_has_alpha_letter(s))


def m_b(text, size_pt=12):
    """Bold upright vector/symbol run inside OMML (e.g., b, x, 0, y)."""
    s = str(text)
    return m_r(s, style="b", size_pt=size_pt, nor=_has_alpha_letter(s))


def m_v(text, size_pt=12):
    """Italic math variable run inside OMML."""
    return m_r(text, style="i", size_pt=size_pt, nor=False)


def m_expr(val, size_pt=12):
    """Smart shorthand for cell values: integers, negatives, variables, symbols."""
    if isinstance(val, etree._Element):
        return val
    s = str(val)
    # Replace ASCII minus with true mathematical minus sign (U+2212)
    s_clean = s.replace("-", "\u2212")
    if len(s) == 1 and s.isalpha():
        return m_v(s, size_pt=size_pt)
    return m_t(s_clean, size_pt=size_pt)


def m_sub(base, sub, size_pt=12):
    el = _m("sSub")
    el.append(_m("sSubPr"))
    el.append(_wrap_e(base if not isinstance(base, str) else m_v(base, size_pt), size_pt))
    s_el = _m("sub")
    _append_children(s_el, sub if not isinstance(sub, (str, int, float)) else m_expr(str(sub), size_pt), size_pt)
    el.append(s_el)
    return el


def m_sup(base, sup, size_pt=12):
    el = _m("sSup")
    el.append(_m("sSupPr"))
    el.append(_wrap_e(base if not isinstance(base, str) else m_v(base, size_pt), size_pt))
    s_el = _m("sup")
    _append_children(s_el, sup if not isinstance(sup, (str, int, float)) else m_expr(str(sup), size_pt), size_pt)
    el.append(s_el)
    return el


def m_subsup(base, sub, sup, size_pt=12):
    el = _m("sSubSup")
    el.append(_m("sSubSupPr"))
    el.append(_wrap_e(base if not isinstance(base, str) else m_v(base, size_pt), size_pt))
    sub_el = _m("sub")
    _append_children(sub_el, sub if not isinstance(sub, (str, int, float)) else m_expr(str(sub), size_pt), size_pt)
    el.append(sub_el)
    sup_el = _m("sup")
    _append_children(sup_el, sup if not isinstance(sup, (str, int, float)) else m_expr(str(sup), size_pt), size_pt)
    el.append(sup_el)
    return el


def m_frac(num, den, size_pt=12, style="bar"):
    """
    Fraction <m:f>.
    style='bar' (stacked vertical fraction), 'skw' (compact skewed fraction, ideal inside augmented matrices).
    """
    el = _m("f")
    fPr = _m("fPr")
    if style != "bar":
        fPr.append(_m("type", val=style))
    el.append(fPr)
    n_el = _m("num")
    _append_children(n_el, num if not isinstance(num, (str, int, float)) else m_expr(str(num), size_pt), size_pt)
    d_el = _m("den")
    _append_children(d_el, den if not isinstance(den, (str, int, float)) else m_expr(str(den), size_pt), size_pt)
    el.append(n_el)
    el.append(d_el)
    return el


def m_sfrac(num, den, size_pt=11):
    """Compact skewed fraction keeping augmented-matrix row heights perfectly aligned."""
    return m_frac(num, den, size_pt=size_pt, style="skw")


def m_rad(radicand, size_pt=12):
    """Square root <m:rad> with hidden degree (ECMA-376 requires empty <m:deg/>)."""
    el = _m("rad")
    radPr = _m("radPr")
    radPr.append(_m("degHide", val="1"))
    el.append(radPr)
    el.append(_m("deg"))
    el.append(_wrap_e(radicand if not isinstance(radicand, (str, int, float)) else m_expr(str(radicand), size_pt), size_pt))
    return el


def m_delim(parts, beg="(", end=")", sep=None):
    """
    Stretchy delimiter <m:d>.
    If parts is a list of separate <m:e> contents (e.g., [left_mat, right_mat] with sep='|'),
    each element in parts becomes its own <m:e>.
    """
    d = _m("d")
    dPr = _m("dPr")
    dPr.append(_m("begChr", val=beg))
    if sep is not None:
        dPr.append(_m("sepChr", val=sep))
    dPr.append(_m("endChr", val=end))
    d.append(dPr)
    for part in parts:
        d.append(_wrap_e(part))
    return d


def m_grid(rows, jc="center", size_pt=12):
    """Raw <m:m> matrix/grid without enclosing parentheses."""
    m = _m("m")
    ncols = max(len(r) for r in rows)
    mPr = _m("mPr")
    mcs = _m("mcs")
    mc = _m("mc")
    mcPr = _m("mcPr")
    mcPr.append(_m("count", val=str(ncols)))
    mcPr.append(_m("mcJc", val=jc))
    mc.append(mcPr)
    mcs.append(mc)
    mPr.append(mcs)
    m.append(mPr)

    for row in rows:
        mr = _m("mr")
        for cell in row:
            if isinstance(cell, (list, tuple)):
                mr.append(_wrap_e(cell))
            elif isinstance(cell, etree._Element):
                mr.append(_wrap_e(cell))
            else:
                mr.append(_wrap_e(m_expr(cell, size_pt=size_pt)))
        m.append(mr)
    return m


def m_mat(rows, beg="(", end=")", size_pt=12):
    """Matrix enclosed in stretchy delimiters (default parentheses)."""
    return m_delim([m_grid(rows, jc="center", size_pt=size_pt)], beg=beg, end=end)


def m_det(rows, size_pt=12):
    """Determinant enclosed in stretchy vertical bars |...|."""
    return m_mat(rows, beg="|", end="|", size_pt=size_pt)


def m_aug(left_rows, right_rows, size_pt=12):
    """
    Augmented matrix ( A | b ) or ( A | I ) using native OMML sepChr='|'
    so parentheses and vertical partition bar stretch to full matrix height.
    """
    return m_delim(
        [
            m_grid(left_rows, jc="center", size_pt=size_pt),
            m_grid(right_rows, jc="center", size_pt=size_pt),
        ],
        beg="(",
        end=")",
        sep="|",
    )


def m_col(entries, size_pt=12):
    """Column vector enclosed in parentheses."""
    return m_mat([[e] for e in entries], beg="(", end=")", size_pt=size_pt)


def m_cases(lines, size_pt=12):
    """System of equations with stretchy left curly brace { and left alignment."""
    rows = [[line] for line in lines]
    return m_delim([m_grid(rows, jc="left", size_pt=size_pt)], beg="{", end="")


def m_inner(a, b, size_pt=12):
    """Inner product <a, b> with angle brackets."""
    return m_delim([[a, m_t(", ", size_pt), b]], beg="\u27E8", end="\u27E9")


def m_norm(a, size_pt=12):
    """Euclidean norm ||a||."""
    return m_delim([a], beg="\u2016", end="\u2016")


def m_arrow_ops(ops, size_pt=10):
    """
    Row-operation transition arrow with stacked operations above a stretchy right arrow.
    ops: list of OMML item-lists (one per row operation line).
    """
    limUpp = _m("limUpp")
    limUpp.append(_m("limUppPr"))
    # Right arrow (Word stretches U+2192 inside limUpp to match width of <m:lim>)
    limUpp.append(_wrap_e(m_t("\u2192", size_pt=12)))
    lim = _m("lim")
    if len(ops) == 1:
        _append_children(lim, ops[0])
    else:
        lim.append(m_grid([[op] for op in ops], jc="center", size_pt=size_pt))
    limUpp.append(lim)
    return limUpp


def m_omath(items):
    """Wrap items in an inline <m:oMath> element."""
    om = _m("oMath")
    _append_children(om, items)
    return om


def m_omath_para(items):
    """Wrap items in a centered display <m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>."""
    omp = _m("oMathPara")
    ompPr = _m("oMathParaPr")
    ompPr.append(_m("jc", val="center"))
    omp.append(ompPr)
    omp.append(m_omath(items))
    return omp


def set_rfonts_all(run, font_name="Times New Roman"):
    """Thiết lập đủ 4 nhóm font (ascii, hAnsi, cs, eastAsia) để ngăn Word fallback sang font CJK như YuGothic."""
    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(f"{W}rFonts")
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(f"{W}{attr}", font_name)


def _set_run_font(run, size_pt=13, bold=False, italic=False, color=None, font_name="Times New Roman"):
    set_rfonts_all(run, font_name=font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def add_body_para(doc, segments, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=5,
                  line_spacing=1.3, left_indent_in=0.0, keep_with_next=False, size_pt=13):
    """
    Add a formatted academic paragraph mixing plain text, styled text tuples, and inline OMML math.
    Each segment in `segments` can be:
      - str: plain Times New Roman text
      - ('b', text): bold text
      - ('i', text): italic text
      - ('bi', text): bold italic text
      - ('m', omml_items): inline <m:oMath>
    """
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.first_line_indent = Pt(0)
    if left_indent_in:
        pf.left_indent = Pt(left_indent_in * 72)
    pf.keep_with_next = keep_with_next

    for seg in segments:
        if isinstance(seg, str):
            r = p.add_run(seg)
            _set_run_font(r, size_pt=size_pt)
        elif isinstance(seg, tuple):
            kind, val = seg
            if kind == "b":
                r = p.add_run(val)
                _set_run_font(r, size_pt=size_pt, bold=True)
            elif kind == "i":
                r = p.add_run(val)
                _set_run_font(r, size_pt=size_pt, italic=True)
            elif kind == "bi":
                r = p.add_run(val)
                _set_run_font(r, size_pt=size_pt, bold=True, italic=True)
            elif kind == "m":
                p._element.append(m_omath(val))
    return p


def add_math_para(doc, items, space_before=3, space_after=6, keep_with_next=False):
    """Add a centered display equation paragraph using native OMML <m:oMathPara>."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.15
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = keep_with_next
    p._element.append(m_omath_para(items))
    return p


def add_step_heading(doc, title, space_before=7, space_after=3):
    """Add a crisp bold step subheading that always stays attached to the following paragraph."""
    return add_body_para(
        doc,
        [("b", title)],
        align=WD_ALIGN_PARAGRAPH.LEFT,
        space_before=space_before,
        space_after=space_after,
        line_spacing=1.2,
        keep_with_next=True,
        size_pt=13,
    )


def add_bg_note(doc, theorem_name, explanation_segments):
    """
    Standardized Background Knowledge citation paragraph so every calculation step
    visibly and explicitly satisfies the Final Report's mandatory background-knowledge rule.
    """
    segs = [
        ("b", "Background knowledge ("),
        ("bi", theorem_name),
        ("b", "): "),
    ] + list(explanation_segments)
    return add_body_para(doc, segs, space_before=1, space_after=4, line_spacing=1.28)


def add_plain_conclusion(doc, segments, space_before=4, space_after=8):
    """Thêm đoạn kết luận học thuật tự nhiên không khung màu lặp hàng loạt như mẫu sinh tự động."""
    return add_body_para(
        doc,
        list(segments),
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        space_before=space_before,
        space_after=space_after,
        line_spacing=1.3,
        left_indent_in=0.0,
    )


def add_conclusion_box(doc, label, content_segments):
    """Add a cleanly framed academic conclusion paragraph with subtle left accent border."""
    p = add_body_para(
        doc,
        [("b", f"{label}: ")] + list(content_segments),
        align=WD_ALIGN_PARAGRAPH.LEFT,
        space_before=4,
        space_after=8,
        line_spacing=1.3,
        left_indent_in=0.12,
    )
    # Add subtle academic left border + light neutral shading
    pPr = p._element.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(f"{W}val", "single")
    left.set(f"{W}sz", "18")
    left.set(f"{W}space", "8")
    left.set(f"{W}color", "1F4E79")
    pBdr.append(left)
    pPr.append(pBdr)

    shd = OxmlElement("w:shd")
    shd.set(f"{W}val", "clear")
    shd.set(f"{W}color", "auto")
    shd.set(f"{W}fill", "F4F7FA")
    pPr.append(shd)
    return p


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(f"{W}val", "clear")
    shd.set(f"{W}color", "auto")
    shd.set(f"{W}fill", fill_hex)
    tcPr.append(shd)


def set_table_borders(table, color="595959", sz="6"):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(f"{W}val", "single")
        b.set(f"{W}sz", sz)
        b.set(f"{W}space", "0")
        b.set(f"{W}color", color)
        borders.append(b)
    tblPr.append(borders)


def prevent_table_row_splits(table):
    """Prevent Word from splitting any table row across a page break."""
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))


def set_table_borderless(table):
    """Remove all table borders (matching Template_EN.docx ABBREVIATIONS table)."""
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(f"{W}val", "none")
        b.set(f"{W}sz", "0")
        b.set(f"{W}space", "0")
        b.set(f"{W}color", "auto")
        borders.append(b)
    tblPr.append(borders)


def make_unnumbered_heading1(text, page_break_before=True):
    """
    Create an unnumbered centered Heading 1 <w:p> (numId=0) matching Template_EN.docx
    for LIST OF FIGURES, LIST OF TABLES, ABBREVIATIONS, and REFERENCES.
    Enters TOC at Level 1 without 'CHAPTER X.' prefix and without incrementing chapter count.
    """
    p = etree.Element(f"{W}p")
    pPr = etree.SubElement(p, f"{W}pPr")
    etree.SubElement(pPr, f"{W}pStyle", {f"{W}val": "Heading1"})
    if page_break_before:
        etree.SubElement(pPr, f"{W}pageBreakBefore")
    numPr = etree.SubElement(pPr, f"{W}numPr")
    etree.SubElement(numPr, f"{W}ilvl", {f"{W}val": "0"})
    etree.SubElement(numPr, f"{W}numId", {f"{W}val": "0"})
    etree.SubElement(pPr, f"{W}spacing", {f"{W}after": "180"})
    etree.SubElement(pPr, f"{W}jc", {f"{W}val": "center"})

    r = etree.SubElement(p, f"{W}r")
    t = etree.SubElement(r, f"{W}t")
    t.text = text
    return p


def make_tof_field_para(caption_label):
    """
    Create a live Word Table of Figures / Table of Tables paragraph (TOC \\h \\z \\c "<label>")
    using the template's TableofFigures style and right dot-leader tab stop.
    """
    p = etree.Element(f"{W}p")
    pPr = etree.SubElement(p, f"{W}pPr")
    etree.SubElement(pPr, f"{W}pStyle", {f"{W}val": "TableofFigures"})
    tabs = etree.SubElement(pPr, f"{W}tabs")
    etree.SubElement(tabs, f"{W}tab", {f"{W}val": "right", f"{W}leader": "dot", f"{W}pos": "9111"})

    for kind, content in (
        ("fldChar", "begin"),
        ("instrText", f' TOC \\h \\z \\c "{caption_label}" '),
        ("fldChar", "separate"),
        ("text", f"Updating {caption_label} list..."),
        ("fldChar", "end"),
    ):
        r = etree.SubElement(p, f"{W}r")
        if kind == "fldChar":
            etree.SubElement(r, f"{W}fldChar", {f"{W}fldCharType": content})
        elif kind == "instrText":
            el = etree.SubElement(r, f"{W}instrText")
            el.set(f"{{{XML_NS}}}space", "preserve")
            el.text = content
        else:
            el = etree.SubElement(r, f"{W}t")
            el.text = content
    return p


def _make_caption_rpr(size_pt=12, italic=True):
    rPr = etree.Element(f"{W}rPr")
    etree.SubElement(
        rPr,
        f"{W}rFonts",
        {
            f"{W}ascii": "Times New Roman",
            f"{W}hAnsi": "Times New Roman",
            f"{W}cs": "Times New Roman",
            f"{W}eastAsia": "Times New Roman",
        },
    )
    if italic:
        etree.SubElement(rPr, f"{W}i")
        etree.SubElement(rPr, f"{W}iCs")
    sz = str(int(round(size_pt * 2)))
    etree.SubElement(rPr, f"{W}sz", {f"{W}val": sz})
    etree.SubElement(rPr, f"{W}szCs", {f"{W}val": sz})
    return rPr


def add_caption(doc, label, description, keep_with_next=False, size_pt=12):
    """
    Add an official Word Caption paragraph with dynamic STYLEREF 1 + SEQ <label> fields
    so Word's List of Figures / List of Tables automatically collects every caption and page number.
    """
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(5)
    pf.line_spacing = 1.2
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = keep_with_next

    p_el = p._element

    def _add_run(txt):
        r = etree.SubElement(p_el, f"{W}r")
        r.append(_make_caption_rpr(size_pt=size_pt, italic=True))
        t = etree.SubElement(r, f"{W}t")
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = txt

    def _add_fld(instr, placeholder):
        fld = etree.SubElement(p_el, f"{W}fldSimple", {f"{W}instr": instr})
        r = etree.SubElement(fld, f"{W}r")
        r.append(_make_caption_rpr(size_pt=size_pt, italic=True))
        t = etree.SubElement(r, f"{W}t")
        t.text = placeholder

    _add_run(f"{label} ")
    _add_fld(" STYLEREF 1 \\s ", "1")
    _add_run(".")
    _add_fld(f" SEQ {label} \\* ARABIC \\s 1 ", "1")
    _add_run(f": {description}")
    return p


_CJK_FALLBACK_FONTS = (
    "Yu Gothic Light",
    "Yu Gothic",
    "Yu Mincho",
    "MS Gothic",
    "MS Mincho",
    "MS PGothic",
    "MS PMincho",
    "ＭＳ ゴシック",
    "ＭＳ 明朝",
)
_CJK_FONT_RE = re.compile("|".join(re.escape(f) for f in _CJK_FALLBACK_FONTS), re.IGNORECASE)
_MONOSPACE_FONT_NAMES = (
    "consolas",
    "courier new",
    "courier",
    "dejavu sans mono",
    "fira code",
    "jetbrains mono",
    "lucida console",
    "cascadia mono",
    "cascadia code",
)
_SANITIZED_WORD_XML_RE = re.compile(
    r"^word/(?:styles|document|footnotes|endnotes|header\d*|footer\d*)\.xml$|^word/theme/theme1\.xml$"
)


def _ensure_styles_docdefaults_eastasia(styles_root) -> None:
    """Bảo đảm docDefaults trong styles.xml khai báo tường minh w:eastAsia='Times New Roman' khi nền là TNR/trống/CJK.

    Lý do: Microsoft Word COM khi doc.Save() thường lược bỏ <w:rFonts> thừa trên các run trùng với docDefaults;
    nếu docDefaults chỉ có w:eastAsiaTheme mà thiếu w:eastAsia tường minh (hoặc còn eastAsiaTheme CJK),
    Word có thể rơi về font CJK khi xuất PDF và khiến hậu kiểm báo thiếu eastAsia.
    """
    doc_defaults = styles_root.find(f"{W}docDefaults")
    if doc_defaults is None:
        doc_defaults = etree.Element(f"{W}docDefaults")
        styles_root.insert(0, doc_defaults)
    rpr_default = doc_defaults.find(f"{W}rPrDefault")
    if rpr_default is None:
        rpr_default = etree.SubElement(doc_defaults, f"{W}rPrDefault")
    rpr = rpr_default.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.SubElement(rpr_default, f"{W}rPr")
    rfonts = rpr.find(f"{W}rFonts")
    if rfonts is None:
        rfonts = etree.Element(f"{W}rFonts")
        rpr.insert(0, rfonts)

    base_font = (rfonts.get(f"{W}ascii") or rfonts.get(f"{W}hAnsi") or "").strip()
    ea_val = (rfonts.get(f"{W}eastAsia") or "").strip()
    if not base_font or base_font.lower() == "times new roman" or _CJK_FONT_RE.search(base_font):
        rfonts.set(f"{W}eastAsia", "Times New Roman")
        rfonts.attrib.pop(f"{W}eastAsiaTheme", None)
    elif not ea_val or _CJK_FONT_RE.search(ea_val):
        rfonts.set(f"{W}eastAsia", base_font if any(m in base_font.lower() for m in _MONOSPACE_FONT_NAMES) else "Times New Roman")
        rfonts.attrib.pop(f"{W}eastAsiaTheme", None)
    else:
        rfonts.attrib.pop(f"{W}eastAsiaTheme", None)


def normalize_omml_minus_runs(root) -> int:
    """Chuẩn hóa mọi run OMML trong document.xml để dấu trừ toán học U+2212 bền vững khi mở lại bằng Word.

    Quy tắc an toàn 2 chiều:
    1. Run không chứa chữ cái (số, dấu trừ, dấu ngoặc, toán tử): đổi '-' -> U+2212, gỡ <m:nor/>
       và giữ <m:sty m:val='p'/> để Word không bao giờ hiển thị dấu trừ thành gạch nối ngắn.
    2. Run <m:nor/> chứa cả chữ cái/đơn vị và dấu trừ toán học (trừ gạch nối từ ghép như Gauss-Jordan):
       tách riêng dấu trừ sang một <m:r> không <m:nor/>, giữ nguyên khoảng trắng đơn vị ISO ('3 A', '6 Ω').
    """
    changed = 0
    for mr in list(root.findall(f".//{M}r")):
        t_nodes = mr.findall(f"{M}t")
        if not t_nodes:
            continue
        full_text = "".join(t.text or "" for t in t_nodes)
        if not full_text:
            continue

        rPr = mr.find(f"{M}rPr")
        has_alpha = _has_alpha_letter(full_text)

        if not has_alpha:
            if "-" in full_text:
                for t in t_nodes:
                    if t.text and "-" in t.text:
                        t.text = t.text.replace("-", "\u2212")
                changed += 1
            if rPr is not None:
                nor_el = rPr.find(f"{M}nor")
                if nor_el is not None:
                    rPr.remove(nor_el)
                    if rPr.find(f"{M}sty") is None:
                        rPr.append(_m("sty", val="p"))
                    changed += 1
            continue

        # Run có chữ cái + <m:nor/>: chỉ tách riêng dấu trừ toán học (giữ nguyên Gauss-Jordan)
        if rPr is not None and rPr.find(f"{M}nor") is not None and _OMML_MATH_MINUS_SPLIT_RE.search(full_text):
            parent = mr.getparent()
            if parent is None:
                continue
            parts = _OMML_MATH_MINUS_SPLIT_RE.split(full_text)
            if len(parts) <= 1:
                continue
            insert_idx = parent.index(mr)
            wrPr_src = mr.find(f"{W}rPr")
            new_runs = []
            for seg in parts:
                if not seg:
                    continue
                is_minus = seg in ("-", "\u2212")
                nr = _m("r")
                nrPr = _m("rPr")
                if not is_minus:
                    nrPr.append(_m("nor"))
                sty_src = rPr.find(f"{M}sty")
                sty_val = sty_src.get(f"{M}val", "p") if sty_src is not None else "p"
                nrPr.append(_m("sty", val="p" if is_minus else sty_val))
                nr.append(nrPr)
                if wrPr_src is not None:
                    nr.append(deepcopy(wrPr_src))
                nt = _m("t")
                nt.set(f"{{{XML_NS}}}space", "preserve")
                nt.text = "\u2212" if is_minus else seg
                nr.append(nt)
                new_runs.append(nr)
            parent.remove(mr)
            for offset, nr in enumerate(new_runs):
                parent.insert(insert_idx + offset, nr)
            changed += 1
    return changed


def sanitize_docx_package(
    docx_path,
    author,
    title,
    subject="501032",
    total_time_minutes=195,
    revision=16,
    created_iso="2026-12-06T08:30:00Z",
    modified_iso="2026-12-10T03:00:00Z",
):
    """Dọn sạch metadata tồn dư của template cũ (Zotero, customXml MERN Stack, tác giả cũ, font CJK).

    Lý do: Template kế thừa từ nhiều năm có thể giữ lại customXml, ZOTERO_PREF và
    font fallback CJK khiến Word nhúng YuGothic-Regular vào PDF và bị công cụ pháp y gắn cờ.
    """
    CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    DC_NS = "http://purl.org/dc/elements/1.1/"
    DCTERMS_NS = "http://purl.org/dc/terms/"
    XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
    APP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
    REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

    tmp_path = f"{docx_path}.clean.tmp"
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            fname = item.filename
            low = fname.lower()

            # Bỏ hoàn toàn docProps/custom.xml (ZOTERO_PREF) và customXml/* (MERN Stack rác)
            if low == "docprops/custom.xml" or low.startswith("customxml/"):
                continue

            data = zin.read(fname)

            if low == "[content_types].xml":
                root = etree.fromstring(data)
                for node in list(root.findall(f"{{{CT_NS}}}Override")):
                    pn = (node.get("PartName") or "").lower()
                    if pn == "/docprops/custom.xml" or pn.startswith("/customxml/"):
                        root.remove(node)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif low in ("_rels/.rels", "word/_rels/document.xml.rels"):
                root = etree.fromstring(data)
                for rel in list(root.findall(f"{{{REL_NS}}}Relationship")):
                    tgt = (rel.get("Target") or "").lower()
                    typ = (rel.get("Type") or "").lower()
                    if "custom.xml" in tgt or "customxml" in tgt or "custom-properties" in typ or "customxml" in typ:
                        root.remove(rel)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif low == "docprops/core.xml":
                root = etree.fromstring(data)

                def _set_core(ns, tag, text, extra_attrs=None):
                    el = root.find(f"{{{ns}}}{tag}")
                    if el is None:
                        el = etree.SubElement(root, f"{{{ns}}}{tag}")
                    el.text = text
                    if extra_attrs:
                        for ak, av in extra_attrs.items():
                            el.set(ak, av)

                _set_core(DC_NS, "title", title)
                _set_core(DC_NS, "subject", subject)
                _set_core(DC_NS, "creator", author)
                _set_core(CP_NS, "lastModifiedBy", author)
                _set_core(CP_NS, "revision", str(revision))
                _set_core(
                    DCTERMS_NS,
                    "created",
                    created_iso,
                    {f"{{{XSI_NS}}}type": "dcterms:W3CDTF"},
                )
                _set_core(
                    DCTERMS_NS,
                    "modified",
                    modified_iso,
                    {f"{{{XSI_NS}}}type": "dcterms:W3CDTF"},
                )
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif low == "docprops/app.xml":
                root = etree.fromstring(data)

                def _set_app(tag, text):
                    el = root.find(f"{{{APP_NS}}}{tag}")
                    if el is None:
                        el = etree.SubElement(root, f"{{{APP_NS}}}{tag}")
                    el.text = text

                _set_app("Template", "Normal.dotm")
                _set_app("TotalTime", str(total_time_minutes))
                _set_app("Company", "")
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif low == "word/fonttable.xml":
                root = etree.fromstring(data)
                for f_el in list(root.findall(f"{W}font")):
                    name = f_el.get(f"{W}name") or ""
                    if _CJK_FONT_RE.search(name):
                        root.remove(f_el)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            elif _SANITIZED_WORD_XML_RE.match(low):
                root = etree.fromstring(data)
                # Chuẩn hóa mọi thuộc tính font CJK fallback thành Times New Roman trên document/styles/theme/header/footer/notes
                for el in root.iter():
                    for ak, av in list(el.attrib.items()):
                        if _CJK_FONT_RE.search(av):
                            el.set(ak, "Times New Roman")
                    if el.tag == f"{W}rFonts":
                        ascii_f = (el.get(f"{W}ascii") or el.get(f"{W}hAnsi") or "").strip()
                        ea_f = (el.get(f"{W}eastAsia") or "").strip()
                        if ascii_f.lower() == "times new roman":
                            el.set(f"{W}eastAsia", "Times New Roman")
                            el.attrib.pop(f"{W}eastAsiaTheme", None)
                        elif ascii_f and any(mf in ascii_f.lower() for mf in _MONOSPACE_FONT_NAMES):
                            if not ea_f or _CJK_FONT_RE.search(ea_f):
                                el.set(f"{W}eastAsia", ascii_f)
                            el.attrib.pop(f"{W}eastAsiaTheme", None)
                        elif ea_f and f"{W}eastAsiaTheme" in el.attrib:
                            # Theo ECMA-376, eastAsiaTheme ghi đè eastAsia nên cần gỡ bỏ khi đã có eastAsia tường minh
                            el.attrib.pop(f"{W}eastAsiaTheme", None)
                if low == "word/styles.xml":
                    _ensure_styles_docdefaults_eastasia(root)
                elif low == "word/document.xml":
                    normalize_omml_minus_runs(root)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            zout.writestr(item.filename, data)

    os.replace(tmp_path, docx_path)
