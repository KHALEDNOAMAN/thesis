# VÍ DỤ THAM KHẢO (Profile B — Phiếu trả lời tối giản SV000001.docx).
# Tệp này được lưu từ bài thi mạng mẫu và dùng đường dẫn tương đối mặc định;
# hãy sao chép mẫu này vào workspace hiện tại và cập nhật đường dẫn trước khi chạy.

import os
from xml.sax.saxutils import escape
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

FONT_BODY = "Times New Roman"
FONT_CODE = "Consolas"
FONT_MATH = "Cambria Math"
COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)


def set_run_font(run, font_name=FONT_BODY, size_pt=12.0, bold=False, italic=False):
    """Thiết lập đầy đủ thuộc tính font (ascii, hAnsi, eastAsia, cs), cỡ chữ và màu đen."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = COLOR_BLACK
    run.bold = bold
    run.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    return run


def format_paragraph(
    p,
    align=None,
    space_before=0.0,
    space_after=2.0,
    line_spacing=1.1,
    left_indent_pt=None,
    keep_with_next=False,
    page_break_before=False,
):
    """Định dạng đoạn văn thống nhất theo chuẩn bài làm final."""
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if left_indent_pt is not None:
        pf.left_indent = Pt(left_indent_pt)
    pf.keep_with_next = keep_with_next
    pf.page_break_before = page_break_before
    return p


def add_spacer(doc, after_pt=2.0):
    """Đoạn đệm nhỏ sau bảng để bảng không dính sát vào tiêu đề/bảng kế tiếp."""
    p = doc.add_paragraph()
    format_paragraph(p, space_before=0.0, space_after=after_pt, line_spacing=1.0)
    r = p.add_run("")
    set_run_font(r, size_pt=4.0)
    return p


# --- OMML Math Helpers (Word Equation chuẩn Cambria Math 12pt) ---
def _math_run_xml(text, upright=True):
    nor = "<m:rPr><m:nor/></m:rPr>" if upright else ""
    escaped = escape(text)
    return (
        f"<m:r>{nor}"
        f'<w:rPr><w:rFonts w:ascii="{FONT_MATH}" w:hAnsi="{FONT_MATH}"/>'
        f'<w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
        f'<m:t xml:space="preserve">{escaped}</m:t></m:r>'
    )


def _math_sup_xml(base_text, sup_text, base_upright=True, sup_upright=True):
    return (
        "<m:sSup>"
        f'<m:sSupPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="{FONT_MATH}" w:hAnsi="{FONT_MATH}"/>'
        f'<w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></m:ctrlPr></m:sSupPr>'
        f"<m:e>{_math_run_xml(base_text, upright=base_upright)}</m:e>"
        f"<m:sup>{_math_run_xml(sup_text, upright=sup_upright)}</m:sup>"
        "</m:sSup>"
    )


def append_omath(p, inner_xml):
    """Chèn 1 biểu thức Word Equation (m:oMath) inline vào cuối đoạn văn."""
    omath = parse_xml(
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"{inner_xml}</m:oMath>"
    )
    p._p.append(omath)


def append_math_text(p, text, upright=True):
    append_omath(p, _math_run_xml(text, upright=upright))


# --- Table XML Helpers ---
def set_table_props(table, col_widths_dxa, border_style="single", border_sz="4"):
    """Thiết lập bảng căn giữa, layout fixed, viền đen 0.5pt và gridCol chuẩn."""
    total_w = sum(col_widths_dxa)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    tblPr = table._tbl.tblPr
    # tblW
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_w))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    # tblLayout = fixed
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    # tblBorders
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders_xml = (
        f"<w:tblBorders {nsdecls('w')}>"
        f'<w:top w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        f'<w:left w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        f'<w:right w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        f'<w:insideV w:val="{border_style}" w:sz="{border_sz}" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    tblPr.append(parse_xml(borders_xml))

    # tblGrid
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
        for w in col_widths_dxa:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(w))
            tblGrid.append(gc)


def set_row_props(row, is_header=False, cant_split=True, min_height_dxa=None):
    trPr = row._tr.get_or_add_trPr()
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))
    if cant_split:
        trPr.append(OxmlElement("w:cantSplit"))
    if min_height_dxa is not None:
        trH = OxmlElement("w:trHeight")
        trH.set(qn("w:val"), str(min_height_dxa))
        trH.set(qn("w:hRule"), "atLeast")
        trPr.append(trH)


def set_cell_props(cell, width_dxa, top=45, bottom=45, left=70, right=70, v_align="center"):
    tcPr = cell._tc.get_or_add_tcPr()
    # tcW
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)

    # vAlign
    if v_align:
        for old in tcPr.findall(qn("w:vAlign")):
            tcPr.remove(old)
        va = OxmlElement("w:vAlign")
        va.set(qn("w:val"), v_align)
        tcPr.append(va)

    # tcMar
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = parse_xml(
        f"<w:tcMar {nsdecls('w')}>"
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tcPr.append(tcMar)


def fill_cell_text(
    cell,
    text,
    width_dxa,
    align=WD_ALIGN_PARAGRAPH.CENTER,
    bold=False,
    italic=False,
    size_pt=11.0,
    top=45,
    bottom=45,
    left=70,
    right=70,
):
    set_cell_props(cell, width_dxa, top=top, bottom=bottom, left=left, right=right, v_align="center")
    p = cell.paragraphs[0]
    format_paragraph(p, align=align, space_before=0.0, space_after=0.0, line_spacing=1.1)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        if idx > 0:
            p.add_run().add_break()
        r = p.add_run(line)
        set_run_font(r, font_name=FONT_BODY, size_pt=size_pt, bold=bold, italic=italic)


def fill_cell_cli(cell, lines, width_dxa):
    """Đổ khối lệnh CLI bằng font Consolas 9.5pt, giãn dòng 1.08, ngắt dòng mềm."""
    set_cell_props(cell, width_dxa, top=55, bottom=55, left=90, right=80, v_align=None)
    p = cell.paragraphs[0]
    format_paragraph(p, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0.0, space_after=0.0, line_spacing=1.08)
    for idx, cmd in enumerate(lines):
        if idx > 0:
            p.add_run().add_break()
        r = p.add_run(cmd)
        set_run_font(r, font_name=FONT_CODE, size_pt=9.5, bold=False, italic=False)


def add_cli_table_3routers(doc, cli_a, cli_b, cli_c):
    """Bảng CLI 4 hàng x 2 cột: hàng 0-1 cho Router A | Router B, hàng 2-3 gộp 2 cột cho Router C."""
    col_widths = [5046, 5046]
    full_w = sum(col_widths)  # 10092 dxa
    tbl = doc.add_table(rows=4, cols=2)
    set_table_props(tbl, col_widths, border_style="single", border_sz="4")

    # Hàng 0: Header Router A | Router B
    set_row_props(tbl.rows[0], is_header=True, cant_split=True)
    fill_cell_text(
        tbl.rows[0].cells[0], "Router A", col_widths[0],
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size_pt=11.0,
        top=45, bottom=45, left=80, right=80,
    )
    fill_cell_text(
        tbl.rows[0].cells[1], "Router B", col_widths[1],
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size_pt=11.0,
        top=45, bottom=45, left=80, right=80,
    )

    # Hàng 1: CLI Router A | Router B
    set_row_props(tbl.rows[1], is_header=False, cant_split=True)
    fill_cell_cli(tbl.rows[1].cells[0], cli_a, col_widths[0])
    fill_cell_cli(tbl.rows[1].cells[1], cli_b, col_widths[1])

    # Hàng 2: Header Router C (merge 2 cột)
    set_row_props(tbl.rows[2], is_header=False, cant_split=True)
    c_hdr = tbl.rows[2].cells[0].merge(tbl.rows[2].cells[1])
    fill_cell_text(
        c_hdr, "Router C", full_w,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size_pt=11.0,
        top=45, bottom=45, left=80, right=80,
    )

    # Hàng 3: CLI Router C (merge 2 cột)
    set_row_props(tbl.rows[3], is_header=False, cant_split=True)
    c_body = tbl.rows[3].cells[0].merge(tbl.rows[3].cells[1])
    fill_cell_cli(c_body, cli_c, full_w)
    return tbl


def add_screenshot_box(doc, fig_label, caption_text, height_dxa=2551):
    """Tạo khung ảnh viền nét đứt 1x1 rộng 17.8cm + dòng chú thích căn giữa ngay bên dưới."""
    tbl = doc.add_table(rows=1, cols=1)
    set_table_props(tbl, [10091], border_style="dashed", border_sz="4")
    set_row_props(tbl.rows[0], is_header=False, cant_split=True, min_height_dxa=height_dxa)
    cell = tbl.rows[0].cells[0]
    fill_cell_text(
        cell,
        "[ Chèn ảnh chụp màn hình vào đây ]",
        10091,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bold=False,
        italic=True,
        size_pt=11.0,
        top=75,
        bottom=75,
        left=100,
        right=100,
    )

    cap = doc.add_paragraph()
    format_paragraph(cap, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2.0, space_after=4.0, line_spacing=1.1)
    r1 = cap.add_run(f"{fig_label}: ")
    set_run_font(r1, size_pt=11.0, bold=True, italic=True)
    r2 = cap.add_run(caption_text)
    set_run_font(r2, size_pt=11.0, bold=False, italic=True)


def add_heading_cau(doc, text, page_break=False):
    p = doc.add_paragraph()
    format_paragraph(
        p,
        space_before=0.0,
        space_after=3.0,
        line_spacing=1.1,
        keep_with_next=True,
        page_break_before=page_break,
    )
    set_run_font(p.add_run(text), size_pt=12.0, bold=True)
    return p


def add_heading_sub(doc, text, space_after=1.5):
    p = doc.add_paragraph()
    format_paragraph(
        p,
        space_before=2.0,
        space_after=space_after,
        line_spacing=1.1,
        keep_with_next=True,
    )
    set_run_font(p.add_run(text), size_pt=12.0, bold=True)
    return p


def add_bullet_l1(doc, text, keep_next=True):
    p = doc.add_paragraph()
    format_paragraph(
        p,
        space_before=2.0,
        space_after=1.5,
        line_spacing=1.1,
        left_indent_pt=9.9,
        keep_with_next=keep_next,
    )
    set_run_font(p.add_run(f"• {text}"), size_pt=12.0, bold=True)
    return p


def add_bullet_l2(doc, parts, left_indent_pt=24.1, space_after=1.5):
    """
    Thêm dòng liệt kê cấp 2 (– ...), hỗ trợ trộn text thường, bold và biểu thức OMML.
    Mỗi phần tử trong parts là tuple:
      ('t', text) -> text thường
      ('b', text) -> text đậm
      ('m', raw_omml_inner_xml) -> công thức OMML
    """
    p = doc.add_paragraph()
    format_paragraph(
        p,
        space_before=0.0,
        space_after=space_after,
        line_spacing=1.1,
        left_indent_pt=left_indent_pt,
    )
    for kind, val in parts:
        if kind == "t":
            set_run_font(p.add_run(val), size_pt=12.0, bold=False)
        elif kind == "b":
            set_run_font(p.add_run(val), size_pt=12.0, bold=True)
        elif kind == "m":
            append_omath(p, val)
    return p


def build_document(output_path):
    doc = Document()

    # Metadata
    doc.core_properties.author = "Nguyen Van A"
    doc.core_properties.last_modified_by = "Nguyen Van A"

    # Page Setup (A4 đứng, lề chuẩn 1.05 / 1.6 cm -> vùng nội dung 17.8 cm)
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.05)
    sec.bottom_margin = Cm(1.05)
    sec.left_margin = Cm(1.6)
    sec.right_margin = Cm(1.6)
    sec.header_distance = Cm(1.27)
    sec.footer_distance = Cm(1.27)

    # Normal style mặc định
    normal = doc.styles["Normal"]
    normal.font.name = FONT_BODY
    normal.font.size = Pt(12.0)
    normal.font.color.rgb = COLOR_BLACK
    nrPr = normal.element.get_or_add_rPr()
    nrFonts = nrPr.find(qn("w:rFonts"))
    if nrFonts is None:
        nrFonts = OxmlElement("w:rFonts")
        nrPr.insert(0, nrFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        nrFonts.set(qn(attr), FONT_BODY)
    normal.paragraph_format.space_before = Pt(0.0)
    normal.paragraph_format.space_after = Pt(2.0)
    normal.paragraph_format.line_spacing = 1.1

    # ==================== THÔNG TIN SINH VIÊN ====================
    p_info = doc.add_paragraph()
    format_paragraph(p_info, space_before=0.0, space_after=4.0, line_spacing=1.1)
    set_run_font(p_info.add_run("Họ và tên: "), bold=True)
    set_run_font(p_info.add_run("NGUYỄN VĂN A — "), bold=False)
    set_run_font(p_info.add_run("MSSV: "), bold=True)
    set_run_font(p_info.add_run("SV000001"), bold=False)

    # ==================== CÂU 1 ====================
    add_heading_cau(doc, "Câu 1 (3 điểm): Thiết kế sơ đồ địa chỉ mạng bằng phương pháp FLSM", page_break=False)

    # --- 1a) Phân tích yêu cầu ---
    add_heading_sub(doc, "a) Phân tích yêu cầu", space_after=1.5)

    p_intro = doc.add_paragraph()
    format_paragraph(p_intro, space_before=0.0, space_after=2.0, line_spacing=1.1)
    set_run_font(p_intro.add_run("Địa chỉ mạng ban đầu "), bold=False)
    set_run_font(p_intro.add_run("10.0.0.0/8"), bold=True)
    set_run_font(p_intro.add_run(" là địa chỉ mạng lớp A có Default Subnet Mask "), bold=False)
    set_run_font(p_intro.add_run("255.0.0.0"), bold=True)
    set_run_font(
        p_intro.add_run(
            " (gồm 8 bit phần Network và 24 bit phần Host). Yêu cầu chia mạng theo phương pháp FLSM "
            "cung cấp số lượng mạng con ít nhất và đáp ứng mức tăng trưởng 20% ở tất cả các khu vực:"
        ),
        bold=False,
    )

    # Số lượng mạng con
    add_bullet_l1(doc, "Số lượng mạng con (Subnets):")
    add_bullet_l2(
        doc,
        [
            (
                "t",
                "– Hiện tại cần 7 mạng con: 4 mạng LAN (Science Building, Art & Drama, Administration, Technology Building) và 3 mạng WAN (liên kết Serial giữa Router A – Router B, Router A – Router C, Router B – Router C).",
            )
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Dự phòng tăng trưởng 20%: "),
            ("m", _math_run_xml("7 + 7 × 20% = 8,4 ⇒")),
            ("t", " cần tối thiểu "),
            ("m", _math_run_xml("9")),
            ("t", " mạng con."),
        ],
    )

    # Số lượng máy host
    add_bullet_l1(doc, "Số lượng máy host mỗi mạng (Hosts):")
    add_bullet_l2(
        doc,
        [
            ("t", "– Khu vực Technology Building (lớn nhất): "),
            ("m", _math_run_xml("320 + 320 × 20% = 384")),
            ("t", " hosts."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Khu vực Science Building: "),
            ("m", _math_run_xml("225 + 225 × 20% = 270")),
            ("t", " hosts."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Khu vực Art & Drama: "),
            ("m", _math_run_xml("75 + 75 × 20% = 90")),
            ("t", " hosts."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Khu vực Administration: "),
            ("m", _math_run_xml("35 + 35 × 20% = 42")),
            ("t", " hosts."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– 3 liên kết WAN (Router A – B, Router A – C, Router B – C): "),
            ("m", _math_run_xml("2")),
            ("t", " hosts/liên kết."),
        ],
    )

    # Tính toán FLSM
    add_bullet_l1(doc, "Tính toán chia mạng con theo FLSM (số mạng con ít nhất):")
    add_bullet_l2(
        doc,
        [
            ("t", "– Để tạo ra tối thiểu "),
            ("m", _math_run_xml("9")),
            ("t", " mạng con với số lượng mạng con ít nhất, số bit cần mượn là "),
            ("m", _math_run_xml("n", upright=False)),
            ("t", " thỏa mãn: "),
            (
                "m",
                _math_sup_xml("2", "n", base_upright=True, sup_upright=False)
                + _math_run_xml(" ≥ 9 ⇒ ")
                + _math_run_xml("n", upright=False)
                + _math_run_xml(" = 4"),
            ),
            ("t", " bit."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Số mạng con tạo thành: "),
            ("m", _math_sup_xml("2", "4", base_upright=True, sup_upright=True) + _math_run_xml(" = 16")),
            ("t", " mạng con (đủ 7 mạng hiện tại và 9 mạng dự phòng)."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Prefix mới: "),
            ("m", _math_run_xml("/8 + 4 = /12")),
            ("t", "."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Subnet Mask mới: "),
            ("b", "255.240.0.0"),
            ("t", "."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Bước nhảy (Block size) ở octet thứ 2: "),
            ("m", _math_run_xml("256 − 240 = 16")),
            ("t", "."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Số bit phần host còn lại: "),
            ("m", _math_run_xml("h", upright=False) + _math_run_xml(" = 32 − 12 = 20")),
            ("t", " bit."),
        ],
    )
    add_bullet_l2(
        doc,
        [
            ("t", "– Số host khả dụng mỗi mạng con: "),
            (
                "m",
                _math_sup_xml("2", "20", base_upright=True, sup_upright=True)
                + _math_run_xml(" − 2 = 1.048.574"),
            ),
            ("t", " hosts (thỏa mãn yêu cầu lớn nhất là 384 hosts)."),
        ],
        space_after=4.0,
    )

    # --- 1b) Bảng kết quả chia mạng con (Subnet Table) ---
    add_heading_sub(doc, "b) Bảng kết quả chia mạng con (Subnet Table)", space_after=2.5)

    subnet_cols = [750, 2200, 1800, 3391, 1950]  # Tổng = 10091 dxa (17.8 cm)
    subnet_headers = [
        "STT",
        "Địa chỉ mạng\n(Network/CIDR)",
        "Subnet Mask",
        "Dải IP khả dụng\n(Usable Host Range)",
        "Địa chỉ\nBroadcast",
    ]

    t_sub = doc.add_table(rows=17, cols=5)
    set_table_props(t_sub, subnet_cols, border_style="single", border_sz="4")
    set_row_props(t_sub.rows[0], is_header=True, cant_split=True)
    for ci, htext in enumerate(subnet_headers):
        fill_cell_text(
            t_sub.rows[0].cells[ci],
            htext,
            subnet_cols[ci],
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            size_pt=11.0,
            top=55,
            bottom=55,
            left=70,
            right=70,
        )

    for k in range(16):
        row = t_sub.rows[k + 1]
        set_row_props(row, is_header=False, cant_split=True)
        o2_start = 16 * k
        o2_end = o2_start + 15
        vals = [
            str(k + 1),
            f"10.{o2_start}.0.0/12",
            "255.240.0.0",
            f"10.{o2_start}.0.1 – 10.{o2_end}.255.254",
            f"10.{o2_end}.255.255",
        ]
        for ci, val in enumerate(vals):
            fill_cell_text(
                row.cells[ci],
                val,
                subnet_cols[ci],
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bold=False,
                italic=False,
                size_pt=11.0,
                top=45,
                bottom=45,
                left=70,
                right=70,
            )

    add_spacer(doc, after_pt=1.5)

    # Phân bổ sử dụng các mạng con bên dưới bảng
    add_bullet_l1(doc, "Phân bổ sử dụng các mạng con:", keep_next=True)
    alloc_lines = [
        ("Mạng 1", " (10.0.0.0/12): Cấp cho LAN Science Building (Router A – Fa0/0).", 1.5),
        ("Mạng 2", " (10.16.0.0/12): Cấp cho LAN Art & Drama (Router C – Fa0/0).", 1.5),
        ("Mạng 3", " (10.32.0.0/12): Cấp cho LAN Administration (Router C – Fa0/1).", 1.5),
        ("Mạng 4", " (10.48.0.0/12): Cấp cho LAN Technology Building (Router B – Fa0/1).", 1.5),
        ("Mạng 5", " (10.64.0.0/12): Cấp cho liên kết WAN Router A (S0/0/0) – Router B (S0/0/1).", 1.5),
        ("Mạng 6", " (10.80.0.0/12): Cấp cho liên kết WAN Router A (S0/0/1) – Router C (S0/0/0).", 1.5),
        ("Mạng 7", " (10.96.0.0/12): Cấp cho liên kết WAN Router B (S0/0/0) – Router C (S0/0/1).", 1.5),
        ("Mạng 8 – Mạng 16", " (10.112.0.0/12 – 10.240.0.0/12): Dự phòng mở rộng (tăng trưởng).", 3.0),
    ]
    for net_label, desc, after in alloc_lines:
        add_bullet_l2(
            doc,
            [("t", "– "), ("b", net_label), ("t", desc)],
            left_indent_pt=24.1,
            space_after=after,
        )

    # --- 1c) Thiết kế bảng địa chỉ (Address Table) ---
    add_heading_sub(doc, "c) Thiết kế bảng địa chỉ (Address Table)", space_after=2.5)

    addr_cols = [2100, 1815, 2041, 2068, 2067]  # Tổng = 10091 dxa (17.8 cm)
    addr_headers = ["Thiết bị", "Cổng (Interface)", "Địa chỉ IP", "Subnet Mask", "Default Gateway"]
    addr_rows = [
        ("Router A", "Fa0/0", "10.0.0.1", "255.240.0.0", "N/A", True),
        ("Router A", "S0/0/0 (DCE)", "10.64.0.1", "255.240.0.0", "N/A", True),
        ("Router A", "S0/0/1 (DCE)", "10.80.0.1", "255.240.0.0", "N/A", True),
        ("Router B", "Fa0/1", "10.48.0.1", "255.240.0.0", "N/A", True),
        ("Router B", "S0/0/1 (DTE)", "10.64.0.2", "255.240.0.0", "N/A", True),
        ("Router B", "S0/0/0 (DCE)", "10.96.0.1", "255.240.0.0", "N/A", True),
        ("Router C", "Fa0/0", "10.16.0.1", "255.240.0.0", "N/A", True),
        ("Router C", "Fa0/1", "10.32.0.1", "255.240.0.0", "N/A", True),
        ("Router C", "S0/0/0 (DTE)", "10.80.0.2", "255.240.0.0", "N/A", True),
        ("Router C", "S0/0/1 (DTE)", "10.96.0.2", "255.240.0.0", "N/A", True),
        ("PC-Science", "NIC", "10.0.0.2", "255.240.0.0", "10.0.0.1", False),
        ("PC-ArtDrama", "NIC", "10.16.0.2", "255.240.0.0", "10.16.0.1", False),
        ("PC-Admin", "NIC", "10.32.0.2", "255.240.0.0", "10.32.0.1", False),
        ("PC-Tech", "NIC", "10.48.0.2", "255.240.0.0", "10.48.0.1", False),
    ]

    t_addr = doc.add_table(rows=1 + len(addr_rows), cols=5)
    set_table_props(t_addr, addr_cols, border_style="single", border_sz="4")
    set_row_props(t_addr.rows[0], is_header=True, cant_split=True)
    for ci, htext in enumerate(addr_headers):
        fill_cell_text(
            t_addr.rows[0].cells[ci],
            htext,
            addr_cols[ci],
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            size_pt=11.0,
            top=55,
            bottom=55,
            left=70,
            right=70,
        )

    for ri, (dev, intf, ip, mask, gw, is_router) in enumerate(addr_rows, start=1):
        row = t_addr.rows[ri]
        set_row_props(row, is_header=False, cant_split=True)
        row_vals = [dev, intf, ip, mask, gw]
        for ci, val in enumerate(row_vals):
            fill_cell_text(
                row.cells[ci],
                val,
                addr_cols[ci],
                align=WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER,
                bold=(ci == 0 and is_router),
                size_pt=11.0,
                top=45,
                bottom=45,
                left=70,
                right=70,
            )

    add_spacer(doc, after_pt=2.0)

    # ==================== CÂU 2 ====================
    add_heading_cau(
        doc,
        "Câu 2 (7 điểm): Mô phỏng triển khai bằng phần mềm Cisco Packet Tracer",
        page_break=True,
    )

    # --- 2a) Vẽ sơ đồ ---
    add_heading_sub(doc, "a) Vẽ sơ đồ sử dụng phần mềm Cisco Packet Tracer", space_after=1.5)
    p_2a = doc.add_paragraph()
    format_paragraph(p_2a, space_before=0.0, space_after=3.0, line_spacing=1.1)
    set_run_font(
        p_2a.add_run(
            "Sử dụng 3 Router 1841 (tắt nguồn, gắn thêm module HWIC-2T vào Slot 0 cho các cổng Serial rồi bật lại), "
            "4 Switch 2960 và các máy PC đại diện cho 4 khu vực. Đấu nối các mạng LAN bằng cáp thẳng "
            "(Copper Straight-Through); nối các liên kết WAN bằng cáp Serial DCE theo cặp: "
            "Router A (S0/0/0) → Router B (S0/0/1), Router A (S0/0/1) → Router C (S0/0/0) và "
            "Router B (S0/0/0) → Router C (S0/0/1)."
        )
    )
    add_screenshot_box(doc, "Hình 2.1", "Sơ đồ mạng trên Cisco Packet Tracer.", height_dxa=3118)

    # --- 2b) Cấu hình các interface ---
    add_heading_sub(doc, "b) Cấu hình các interface cho các Router A, Router B, Router C", space_after=1.5)
    p_2b = doc.add_paragraph()
    format_paragraph(p_2b, space_before=0.0, space_after=2.5, line_spacing=1.1, keep_with_next=True)
    set_run_font(
        p_2b.add_run(
            "Đặt địa chỉ IP cho các cổng trên Router A, Router B, Router C theo bảng địa chỉ ở Câu 1c, "
            "đặt xung nhịp clock rate 64000 tại đầu DCE và bật cổng bằng lệnh no shutdown:"
        )
    )

    cli_if_a = [
        "Router> enable",
        "Router# configure terminal",
        "Router(config)# hostname RouterA",
        "RouterA(config)# interface fa0/0",
        "RouterA(config-if)# ip address 10.0.0.1 255.240.0.0",
        "RouterA(config-if)# no shutdown",
        "RouterA(config-if)# exit",
        "RouterA(config)# interface s0/0/0",
        "RouterA(config-if)# ip address 10.64.0.1 255.240.0.0",
        "RouterA(config-if)# clock rate 64000",
        "RouterA(config-if)# no shutdown",
        "RouterA(config-if)# exit",
        "RouterA(config)# interface s0/0/1",
        "RouterA(config-if)# ip address 10.80.0.1 255.240.0.0",
        "RouterA(config-if)# clock rate 64000",
        "RouterA(config-if)# no shutdown",
        "RouterA(config-if)# end",
        "RouterA# show ip interface brief",
    ]
    cli_if_b = [
        "Router> enable",
        "Router# configure terminal",
        "Router(config)# hostname RouterB",
        "RouterB(config)# interface fa0/1",
        "RouterB(config-if)# ip address 10.48.0.1 255.240.0.0",
        "RouterB(config-if)# no shutdown",
        "RouterB(config-if)# exit",
        "RouterB(config)# interface s0/0/1",
        "RouterB(config-if)# ip address 10.64.0.2 255.240.0.0",
        "RouterB(config-if)# no shutdown",
        "RouterB(config-if)# exit",
        "RouterB(config)# interface s0/0/0",
        "RouterB(config-if)# ip address 10.96.0.1 255.240.0.0",
        "RouterB(config-if)# clock rate 64000",
        "RouterB(config-if)# no shutdown",
        "RouterB(config-if)# end",
        "RouterB# show ip interface brief",
    ]
    cli_if_c = [
        "Router> enable",
        "Router# configure terminal",
        "Router(config)# hostname RouterC",
        "RouterC(config)# interface fa0/0",
        "RouterC(config-if)# ip address 10.16.0.1 255.240.0.0",
        "RouterC(config-if)# no shutdown",
        "RouterC(config-if)# exit",
        "RouterC(config)# interface fa0/1",
        "RouterC(config-if)# ip address 10.32.0.1 255.240.0.0",
        "RouterC(config-if)# no shutdown",
        "RouterC(config-if)# exit",
        "RouterC(config)# interface s0/0/0",
        "RouterC(config-if)# ip address 10.80.0.2 255.240.0.0",
        "RouterC(config-if)# no shutdown",
        "RouterC(config-if)# exit",
        "RouterC(config)# interface s0/0/1",
        "RouterC(config-if)# ip address 10.96.0.2 255.240.0.0",
        "RouterC(config-if)# no shutdown",
        "RouterC(config-if)# end",
        "RouterC# show ip interface brief",
    ]
    add_cli_table_3routers(doc, cli_if_a, cli_if_b, cli_if_c)
    add_spacer(doc, after_pt=2.0)

    add_screenshot_box(doc, "Hình 2.2", "Cấu hình interface trên Router A.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.3", "Cấu hình interface trên Router B.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.4", "Cấu hình interface trên Router C.", height_dxa=2551)

    # --- 2c) Cấu hình địa chỉ cho các thiết bị đầu cuối (PC) ---
    add_heading_sub(doc, "c) Cấu hình địa chỉ cho các thiết bị đầu cuối (PC)", space_after=1.5)
    p_2c = doc.add_paragraph()
    format_paragraph(p_2c, space_before=0.0, space_after=1.5, line_spacing=1.1, keep_with_next=True)
    set_run_font(
        p_2c.add_run(
            "Vào Desktop → IP Configuration trên từng máy PC để đặt địa chỉ IP tĩnh, Subnet Mask và Default Gateway:"
        )
    )

    pc_items = [
        ("– PC-Science: ", "IP 10.0.0.2, Subnet Mask 255.240.0.0, Default Gateway 10.0.0.1.", 1.5),
        ("– PC-ArtDrama: ", "IP 10.16.0.2, Subnet Mask 255.240.0.0, Default Gateway 10.16.0.1.", 1.5),
        ("– PC-Admin: ", "IP 10.32.0.2, Subnet Mask 255.240.0.0, Default Gateway 10.32.0.1.", 1.5),
        ("– PC-Tech: ", "IP 10.48.0.2, Subnet Mask 255.240.0.0, Default Gateway 10.48.0.1.", 3.0),
    ]
    for label, desc, after in pc_items:
        add_bullet_l2(doc, [("b", label), ("t", desc)], left_indent_pt=14.15, space_after=after)

    add_screenshot_box(doc, "Hình 2.5", "Cấu hình IP trên PC-Science.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.6", "Cấu hình IP trên PC-ArtDrama.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.7", "Cấu hình IP trên PC-Admin.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.8", "Cấu hình IP trên PC-Tech.", height_dxa=2551)

    # --- 2d) Cấu hình định tuyến động RIP ---
    add_heading_sub(
        doc,
        "d) Cấu hình định tuyến động sử dụng giao thức định tuyến RIP trên các Router",
        space_after=1.5,
    )
    p_2d = doc.add_paragraph()
    format_paragraph(p_2d, space_before=0.0, space_after=2.5, line_spacing=1.1, keep_with_next=True)
    set_run_font(
        p_2d.add_run(
            "Cấu hình RIPv2 (version 2) trên cả ba Router, tắt tự động gộp mạng (no auto-summary) "
            "và khai báo mạng 10.0.0.0 để quảng bá các mạng con /12 kết nối trực tiếp:"
        )
    )

    def make_rip_cli(host):
        return [
            f"{host}# configure terminal",
            f"{host}(config)# router rip",
            f"{host}(config-router)# version 2",
            f"{host}(config-router)# no auto-summary",
            f"{host}(config-router)# network 10.0.0.0",
            f"{host}(config-router)# end",
            f"{host}# show ip route",
        ]

    add_cli_table_3routers(
        doc,
        make_rip_cli("RouterA"),
        make_rip_cli("RouterB"),
        make_rip_cli("RouterC"),
    )
    add_spacer(doc, after_pt=2.0)

    add_screenshot_box(doc, "Hình 2.9", "Cấu hình RIP và bảng định tuyến trên Router A.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.10", "Cấu hình RIP và bảng định tuyến trên Router B.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.11", "Cấu hình RIP và bảng định tuyến trên Router C.", height_dxa=2551)

    # --- 2e) Kiểm tra kết nối ---
    add_heading_sub(doc, "e) Kiểm tra kết nối giữa các máy tính thuộc các mạng khác nhau", space_after=1.5)
    p_2e = doc.add_paragraph()
    format_paragraph(p_2e, space_before=0.0, space_after=1.5, line_spacing=1.1, keep_with_next=True)
    set_run_font(
        p_2e.add_run("Mở Command Prompt trên các máy PC và dùng lệnh ping kiểm tra kết nối giữa 4 mạng LAN:")
    )

    ping_items = [
        ("– Từ PC-Science (10.0.0.2) ping tới PC-ArtDrama: ping 10.16.0.2", 1.5),
        ("– Từ PC-Science (10.0.0.2) ping tới PC-Admin: ping 10.32.0.2", 1.5),
        ("– Từ PC-Science (10.0.0.2) ping tới PC-Tech: ping 10.48.0.2", 1.5),
        ("– Từ PC-ArtDrama (10.16.0.2) ping tới PC-Tech: ping 10.48.0.2", 3.0),
    ]
    for line, after in ping_items:
        add_bullet_l2(doc, [("t", line)], left_indent_pt=14.15, space_after=after)

    add_screenshot_box(
        doc, "Hình 2.12", "Kết quả ping từ PC-Science sang PC-ArtDrama và PC-Admin.", height_dxa=2551
    )
    add_screenshot_box(doc, "Hình 2.13", "Kết quả ping từ PC-Science sang PC-Tech.", height_dxa=2551)
    add_screenshot_box(doc, "Hình 2.14", "Kết quả ping từ PC-ArtDrama sang PC-Tech.", height_dxa=2551)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    actual_path = output_path
    try:
        doc.save(output_path)
    except PermissionError:
        base, ext = os.path.splitext(output_path)
        actual_path = f"{base}_Updated{ext}"
        doc.save(actual_path)
        print(f"PRIMARY LOCKED BY WORD -> FALLBACK SAVED: {actual_path} ({os.path.getsize(actual_path)} bytes)")
        return actual_path
    print(f"SAVED: {actual_path} ({os.path.getsize(actual_path)} bytes)")
    return actual_path


if __name__ == "__main__":
    out_path = os.path.join(os.getcwd(), "output", "SV000001_Final_Test.docx")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    build_document(out_path)
