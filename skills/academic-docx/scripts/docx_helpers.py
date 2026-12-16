"""
Thư viện hàm dựng tài liệu Word (.docx) dùng chung cho mọi loại tiểu luận, báo cáo và phiếu bài làm.

Thiết kế:
- Tái sử dụng trực tiếp các hàm nền từ omml_builder.py (add_caption, set_rfonts_all,
  sanitize_docx_package, set_table_borders, prevent_table_row_splits, make_unnumbered_heading1,
  make_tof_field_para) để tránh nhân bản mã nguồn.
- Mọi run văn bản đều được gán đủ 4 nhóm font (ascii, hAnsi, cs, eastAsia) nhằm ngăn
  Microsoft Word fallback sang font CJK (YuGothic) khi xuất PDF.
"""
import os
import re
import sys
from lxml import etree
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from omml_builder import (
    W,
    XML_NS,
    add_caption,
    make_tof_field_para,
    make_unnumbered_heading1,
    prevent_table_row_splits,
    sanitize_docx_package,
    set_rfonts_all,
    set_table_borders,
)

BLACK_RGB = RGBColor(0x00, 0x00, 0x00)


def _format_run(run, font_name="Times New Roman", size_pt=13, bold=False, italic=False, color=BLACK_RGB):
    """Định dạng chuẩn một run chữ kèm đủ 4 thuộc tính rFonts."""
    set_rfonts_all(run, font_name=font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    return run


def configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3):
    """Chuẩn hóa style Normal mặc định của tài liệu mới tạo (đủ 4 thuộc tính rFonts, chữ đen)."""
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(size_pt)
    normal.font.color.rgb = BLACK_RGB
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(f"{W}rFonts")
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(f"{W}{attr}", font_name)
    normal.paragraph_format.line_spacing = line_spacing
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(4)
    return normal


def set_page_margins(
    doc,
    top_cm=3.0,
    bottom_cm=3.0,
    left_cm=3.5,
    right_cm=2.0,
    section_idx=None,
    page_width_cm=21.0,
    page_height_cm=29.7,
):
    """Thiết lập khổ giấy (mặc định A4) và lề trang (cm) cho một hoặc toàn bộ Section."""
    sections = [doc.sections[section_idx]] if section_idx is not None else list(doc.sections)
    for sec in sections:
        sec.page_width = Cm(page_width_cm)
        sec.page_height = Cm(page_height_cm)
        sec.top_margin = Cm(top_cm)
        sec.bottom_margin = Cm(bottom_cm)
        sec.left_margin = Cm(left_cm)
        sec.right_margin = Cm(right_cm)


def add_plain_paragraph(
    doc,
    text,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    size_pt=13,
    line_spacing=1.3,
    first_line_cm=1.27,
    space_before=0,
    space_after=5,
    bold=False,
    italic=False,
    keep_with_next=False,
    font_name="Times New Roman",
):
    """Thêm đoạn văn xuôi học thuật sạch với đủ 4 thuộc tính font và lùi đầu dòng chuẩn."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.first_line_indent = Cm(first_line_cm) if first_line_cm else Pt(0)
    pf.keep_with_next = keep_with_next
    r = p.add_run(text)
    _format_run(r, font_name=font_name, size_pt=size_pt, bold=bold, italic=italic)
    return p


def add_heading_numbered(
    doc,
    text,
    level=1,
    page_break_before=False,
    size_pt=None,
    align=None,
    space_before=None,
    space_after=None,
    font_name="Times New Roman",
):
    """Thêm tiêu đề chuẩn Heading 1/2/3 để Word tự lập Mục lục (TOC) và bookmark PDF."""
    lvl = max(1, min(int(level), 4))
    p = doc.add_paragraph(style=f"Heading {lvl}")
    default_size = {1: 16, 2: 13, 3: 13, 4: 13}[lvl]
    default_align = WD_ALIGN_PARAGRAPH.CENTER if lvl == 1 else WD_ALIGN_PARAGRAPH.LEFT
    default_before = {1: 0, 2: 10, 3: 8, 4: 6}[lvl]
    default_after = {1: 10, 2: 4, 3: 3, 4: 2}[lvl]

    p.alignment = align if align is not None else default_align
    pf = p.paragraph_format
    pf.page_break_before = page_break_before
    pf.space_before = Pt(default_before if space_before is None else space_before)
    pf.space_after = Pt(default_after if space_after is None else space_after)
    pf.line_spacing = 1.2
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = True

    r = p.add_run(text)
    _format_run(
        r,
        font_name=font_name,
        size_pt=default_size if size_pt is None else size_pt,
        bold=True,
        italic=(lvl == 3),
    )
    return p


def add_toc_field(doc, levels="1-3", placeholder="Nhấn Update Field hoặc xuất qua export_pdf.py để cập nhật Mục lục."):
    """Chèn trường Mục lục động chuẩn Word (TOC \\o '1-3' \\h \\z \\u)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    p_el = p._element

    def _add_rpr(r_el):
        rPr = etree.SubElement(r_el, f"{W}rPr")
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
        etree.SubElement(rPr, f"{W}sz", {f"{W}val": "26"})
        etree.SubElement(rPr, f"{W}szCs", {f"{W}val": "26"})

    for kind, val in (
        ("fldChar", "begin"),
        ("instrText", f' TOC \\o "{levels}" \\h \\z \\u '),
        ("fldChar", "separate"),
        ("text", placeholder),
        ("fldChar", "end"),
    ):
        r_el = etree.SubElement(p_el, f"{W}r")
        _add_rpr(r_el)
        if kind == "fldChar":
            etree.SubElement(r_el, f"{W}fldChar", {f"{W}fldCharType": val})
        elif kind == "instrText":
            el = etree.SubElement(r_el, f"{W}instrText")
            el.set(f"{{{XML_NS}}}space", "preserve")
            el.text = val
        else:
            el = etree.SubElement(r_el, f"{W}t")
            el.text = val
    return p


def add_bullets(
    doc,
    items,
    level=0,
    size_pt=13,
    line_spacing=1.3,
    space_after=3,
    bullet_chars=("•", "-"),
    font_name="Times New Roman",
):
    """Thêm danh sách gạch đầu dòng tối đa 2 cấp.

    Mỗi phần tử trong items có thể là:
    - str: một mục ở cấp hiện tại.
    - (lead_bold, body_text): mục có phần đầu in đậm + nội dung thường.
    - (text_or_pair, [sub_items...]): mục cấp 0 kèm danh sách con cấp 1.
    """
    created = []
    indent_by_level = {0: (0.75, -0.45), 1: (1.45, -0.45)}

    def _emit_one(entry, lvl):
        left_cm, hang_cm = indent_by_level.get(lvl, (1.45, -0.45))
        marker = bullet_chars[min(lvl, len(bullet_chars) - 1)]
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.left_indent = Cm(left_cm)
        pf.first_line_indent = Cm(hang_cm)
        pf.space_before = Pt(0)
        pf.space_after = Pt(space_after)
        pf.line_spacing = line_spacing

        _format_run(p.add_run(f"{marker} "), font_name=font_name, size_pt=size_pt)
        if isinstance(entry, tuple) and len(entry) == 2 and isinstance(entry[0], str) and isinstance(entry[1], str):
            _format_run(p.add_run(entry[0]), font_name=font_name, size_pt=size_pt, bold=True)
            _format_run(p.add_run(entry[1]), font_name=font_name, size_pt=size_pt)
        else:
            _format_run(p.add_run(str(entry)), font_name=font_name, size_pt=size_pt)
        created.append(p)

    for item in items:
        if isinstance(item, tuple) and len(item) == 2 and isinstance(item[1], list):
            _emit_one(item[0], level)
            for sub in item[1]:
                _emit_one(sub, min(level + 1, 1))
        else:
            _emit_one(item, level)
    return created


def _set_cell_margins(table, top=50, bottom=50, left=70, right=70):
    tblPr = table._tbl.tblPr
    old = tblPr.find(f"{W}tblCellMar")
    if old is not None:
        tblPr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(f"{W}w", str(val))
        node.set(f"{W}type", "dxa")
        mar.append(node)
    tblPr.append(mar)


def _set_table_fixed_width(table, width_cm):
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(f"{W}type", "fixed")
    tblPr.append(layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(f"{W}w", str(int(round(width_cm * 566.929))))
    tblW.set(f"{W}type", "dxa")
    tblPr.append(tblW)


def _set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _set_row_height_at_least(row, height_cm):
    trPr = row._tr.get_or_add_trPr()
    trH = OxmlElement("w:trHeight")
    trH.set(f"{W}val", str(int(round(height_cm * 566.929))))
    trH.set(f"{W}hRule", "atLeast")
    trPr.append(trH)


def add_code_block(
    doc,
    code_text,
    title=None,
    font_size_pt=9.5,
    line_spacing=1.08,
    width_cm=15.5,
    border_color="404040",
):
    """Chèn khung mã nguồn / lệnh CLI dùng Consolas viền mảnh, ngắt dòng bằng <w:br/>."""
    nrows = 2 if title else 1
    tbl = doc.add_table(rows=nrows, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_fixed_width(tbl, width_cm)
    set_table_borders(tbl, color=border_color, sz="4")
    _set_cell_margins(tbl, top=55, bottom=55, left=100, right=100)
    prevent_table_row_splits(tbl)

    if title:
        _set_row_header(tbl.rows[0])
        c0 = tbl.rows[0].cells[0]
        c0.width = Cm(width_cm)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.keep_with_next = True
        _format_run(p0.add_run(title), font_name="Times New Roman", size_pt=10.5, bold=True)
        code_cell = tbl.rows[1].cells[0]
    else:
        code_cell = tbl.rows[0].cells[0]

    code_cell.width = Cm(width_cm)
    p = code_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = line_spacing
    pf.first_line_indent = Pt(0)

    lines = code_text.rstrip("\n").splitlines()
    for idx, line in enumerate(lines):
        r = p.add_run(line)
        _format_run(r, font_name="Consolas", size_pt=font_size_pt)
        if idx < len(lines) - 1:
            r.add_break()
    return tbl


def _add_seq_only_caption(doc, label, description, keep_with_next=False, size_pt=12):
    """Tạo chú thích Caption động dùng trường SEQ <label> cho tài liệu không đánh số chương."""
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(5)
    pf.line_spacing = 1.2
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = keep_with_next

    p_el = p._element

    def _mk_rpr():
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
        etree.SubElement(rPr, f"{W}i")
        etree.SubElement(rPr, f"{W}iCs")
        etree.SubElement(rPr, f"{W}color", {f"{W}val": "000000"})
        sz = str(int(round(size_pt * 2)))
        etree.SubElement(rPr, f"{W}sz", {f"{W}val": sz})
        etree.SubElement(rPr, f"{W}szCs", {f"{W}val": sz})
        return rPr

    def _run(txt):
        r = etree.SubElement(p_el, f"{W}r")
        r.append(_mk_rpr())
        t = etree.SubElement(r, f"{W}t")
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = txt

    _run(f"{label} ")
    fld = etree.SubElement(p_el, f"{W}fldSimple", {f"{W}instr": f" SEQ {label} \\* ARABIC "})
    rf = etree.SubElement(fld, f"{W}r")
    rf.append(_mk_rpr())
    tf = etree.SubElement(rf, f"{W}t")
    tf.text = "1"
    _run(f": {description}")
    return p


def add_figure(
    doc,
    image_path=None,
    caption_text="",
    label="Hình",
    width_cm=14.0,
    placeholder_height_cm=4.8,
    dashed_placeholder=True,
    chapter_numbered=True,
    placeholder_label="[ Chèn ảnh chụp màn hình / sơ đồ vào đây ]",
):
    """Chèn hình ảnh thật hoặc khung chèn ảnh nét đứt, đi kèm Caption trường động."""
    if image_path and os.path.isfile(image_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(4)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(image_path, width=Cm(width_cm))
        anchor = p_img
    else:
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _set_table_fixed_width(tbl, width_cm)
        tblPr = tbl._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        b_val = "dashed" if dashed_placeholder else "single"
        for side in ("top", "left", "bottom", "right"):
            b = OxmlElement(f"w:{side}")
            b.set(f"{W}val", b_val)
            b.set(f"{W}sz", "4")
            b.set(f"{W}space", "0")
            b.set(f"{W}color", "000000")
            borders.append(b)
        tblPr.append(borders)
        prevent_table_row_splits(tbl)
        _set_row_height_at_least(tbl.rows[0], placeholder_height_cm)
        cell = tbl.rows[0].cells[0]
        cell.width = Cm(width_cm)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        _format_run(p.add_run(placeholder_label), size_pt=11, italic=True)
        anchor = tbl

    cap = None
    if caption_text:
        if chapter_numbered:
            cap = add_caption(doc, label, caption_text, keep_with_next=False, size_pt=12)
        else:
            cap = _add_seq_only_caption(doc, label, caption_text, keep_with_next=False, size_pt=11)
    return anchor, cap


def add_table_from_rows(
    doc,
    headers,
    rows,
    col_widths_cm=None,
    total_width_cm=15.5,
    font_size_pt=11,
    align_cols=None,
    keep_together=True,
    repeat_header=True,
    italic_row_indices=None,
    border_color="000000",
    border_sz="4",
    caption_text=None,
    caption_label="Bảng",
    chapter_numbered=True,
):
    """Dựng bảng dữ liệu chuẩn học thuật với tblHeader, cantSplit và keep_with_next chống rách dòng."""
    if caption_text:
        if chapter_numbered:
            add_caption(doc, caption_label, caption_text, keep_with_next=True, size_pt=12)
        else:
            _add_seq_only_caption(doc, caption_label, caption_text, keep_with_next=True, size_pt=11)

    ncols = len(headers)
    if col_widths_cm is None:
        col_widths_cm = [total_width_cm / ncols] * ncols
    width_sum = sum(col_widths_cm)
    italic_set = set(italic_row_indices or ())

    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_fixed_width(tbl, width_sum)
    set_table_borders(tbl, color=border_color, sz=border_sz)
    _set_cell_margins(tbl, top=50, bottom=50, left=70, right=70)
    prevent_table_row_splits(tbl)

    if repeat_header:
        _set_row_header(tbl.rows[0])

    # Hàng tiêu đề
    for ci, h_text in enumerate(headers):
        cell = tbl.rows[0].cells[ci]
        cell.width = Cm(col_widths_cm[ci])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.1
        p.paragraph_format.keep_with_next = True
        _format_run(p.add_run(str(h_text)), size_pt=font_size_pt, bold=True)

    # Các hàng dữ liệu
    for ri, row_vals in enumerate(rows):
        row = tbl.rows[ri + 1]
        is_last = ri == len(rows) - 1
        is_italic = ri in italic_set
        for ci, val in enumerate(row_vals):
            cell = row.cells[ci]
            cell.width = Cm(col_widths_cm[ci])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            if align_cols and ci < len(align_cols):
                p.alignment = align_cols[ci]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            # Giữ toàn bộ hàng trừ hàng cuối dính nhau nếu bảng gọn; bảng dài chỉ cần tblHeader
            p.paragraph_format.keep_with_next = bool(keep_together and not is_last)
            _format_run(p.add_run(str(val)), size_pt=font_size_pt, italic=is_italic)

    return tbl


_ITALIC_SPLIT_RE = re.compile(r"(\*[^*]+\*)")


def add_reference_list(
    doc,
    entries,
    size_pt=13,
    line_spacing=1.3,
    space_after=5,
    hanging_cm=1.27,
    font_name="Times New Roman",
):
    """Thêm danh mục Tài liệu tham khảo thụt treo (APA 7 hoặc IEEE).

    Mỗi mục có thể là chuỗi có cú pháp *in nghiêng* cho tên sách/tạp chí,
    hoặc danh sách tuple [('plain'|'i'|'b', text), ...].
    """
    created = []
    for entry in entries:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.left_indent = Cm(hanging_cm)
        pf.first_line_indent = Cm(-hanging_cm)
        pf.space_before = Pt(0)
        pf.space_after = Pt(space_after)
        pf.line_spacing = line_spacing

        if isinstance(entry, str):
            parts = _ITALIC_SPLIT_RE.split(entry)
            for part in parts:
                if not part:
                    continue
                if part.startswith("*") and part.endswith("*") and len(part) >= 3:
                    _format_run(p.add_run(part[1:-1]), font_name=font_name, size_pt=size_pt, italic=True)
                else:
                    _format_run(p.add_run(part), font_name=font_name, size_pt=size_pt)
        else:
            for kind, text in entry:
                _format_run(
                    p.add_run(text),
                    font_name=font_name,
                    size_pt=size_pt,
                    bold=(kind == "b"),
                    italic=(kind == "i"),
                )
        created.append(p)
    return created


__all__ = [
    "add_bullets",
    "add_caption",
    "add_code_block",
    "add_figure",
    "add_heading_numbered",
    "add_plain_paragraph",
    "add_reference_list",
    "add_table_from_rows",
    "add_toc_field",
    "configure_normal_style",
    "make_tof_field_para",
    "make_unnumbered_heading1",
    "prevent_table_row_splits",
    "sanitize_docx_package",
    "set_page_margins",
    "set_rfonts_all",
    "set_table_borders",
]
