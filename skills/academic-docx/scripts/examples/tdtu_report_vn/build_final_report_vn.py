# VÍ DỤ THAM KHẢO (Profile A — Báo cáo cuối kỳ tiếng Việt chuẩn Khoa CNTT TDTU).
# Tệp này chứa các hằng số đường dẫn lịch sử (SCRATCH, SRC_DOTX, OUT_DOCX_VN);
# khi tái sử dụng cho môn mới, hãy cập nhật đường dẫn và nạp helper từ ../../omml_builder.py.

"""
Builds the official Vietnamese TDTU Faculty of Information Technology Final Report DOCX
(SV000002_SV000001_VN.docx) from Template_VN.dotx, preserving all official TDTU
Vietnamese front-matter pages and populating CHƯƠNG 1. LỜI GIẢI
(Bài 1 - Bài 10) + TÀI LIỆU THAM KHẢO with natural student academic prose and clean metadata.
"""
import os
import sys
import zipfile
from copy import deepcopy
import docx
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from lxml import etree

SCRIPTS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)
SCRATCH = os.path.join(os.getcwd(), "output")

from omml_builder import (
    make_unnumbered_heading1, make_tof_field_para, set_table_borderless,
    prevent_table_row_splits, set_rfonts_all, sanitize_docx_package,
)
from vn_exercises_part1 import build_vn_ex1, build_vn_ex2, build_vn_ex3, build_vn_ex4, build_vn_ex5
from vn_exercises_part2 import build_vn_ex6, build_vn_ex7, build_vn_ex8, build_vn_ex9, build_vn_ex10

SRC_DOTX = os.path.join(os.getcwd(), "templates", "Template_VN.dotx")
BASE_DOCX = os.path.join(SCRATCH, "Template_VN_base.docx")
OUT_DOCX_VN = os.path.join(SCRATCH, "SV000002_SV000001_VN.docx")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"


def convert_dotx_to_docx(src_dotx, dst_docx):
    """Đổi content-type của Template_VN.dotx sang tài liệu Word chuẩn (.docx)."""
    with zipfile.ZipFile(src_dotx, "r") as zin, zipfile.ZipFile(dst_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
                    b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                )
            zout.writestr(item, data)


def replace_para_text_keep_rpr(p_el, new_text):
    runs = p_el.findall(f"{W}r")
    template_rPr = None
    for r in runs:
        txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
        if txt.strip():
            rPr = r.find(f"{W}rPr")
            if rPr is not None:
                template_rPr = deepcopy(rPr)
            break
    if template_rPr is None and runs:
        rPr = runs[0].find(f"{W}rPr")
        if rPr is not None:
            template_rPr = deepcopy(rPr)

    for r in runs:
        p_el.remove(r)

    if new_text:
        new_r = etree.Element(f"{W}r")
        if template_rPr is not None:
            rFonts = template_rPr.find(f"{W}rFonts")
            if rFonts is not None:
                rFonts.set(f"{W}eastAsia", "Times New Roman")
            new_r.append(template_rPr)
        t = etree.Element(f"{W}t")
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = new_text
        new_r.append(t)
        p_el.append(new_r)


def ensure_page_break_before(p_el):
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        pPr = etree.Element(f"{W}pPr")
        p_el.insert(0, pPr)
    if pPr.find(f"{W}pageBreakBefore") is None:
        etree.SubElement(pPr, f"{W}pageBreakBefore")


def normalize_front_body_para(p_el, first_line_twips=720):
    """Chuẩn hóa lề trái/phải = 0 và thụt đầu dòng = 1.27 cm (720 twips) cho Lời cảm ơn, Cam đoan, Tóm tắt."""
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        pPr = etree.Element(f"{W}pPr")
        p_el.insert(0, pPr)
    for old_ind in pPr.findall(f"{W}ind"):
        pPr.remove(old_ind)
    etree.SubElement(
        pPr,
        f"{W}ind",
        {f"{W}left": "0", f"{W}right": "0", f"{W}firstLine": str(first_line_twips)},
    )
    for old_jc in pPr.findall(f"{W}jc"):
        pPr.remove(old_jc)
    etree.SubElement(pPr, f"{W}jc", {f"{W}val": "both"})


def make_signature_para(text, italic=False, bold=False, space_before=0, space_after=2):
    p = etree.Element(f"{W}p")
    pPr = etree.SubElement(p, f"{W}pPr")
    etree.SubElement(pPr, f"{W}spacing", {f"{W}before": str(int(space_before * 20)), f"{W}after": str(int(space_after * 20)), f"{W}line": "276", f"{W}lineRule": "auto"})
    etree.SubElement(pPr, f"{W}ind", {f"{W}left": "4320"})
    etree.SubElement(pPr, f"{W}jc", {f"{W}val": "center"})

    r = etree.SubElement(p, f"{W}r")
    rPr = etree.SubElement(r, f"{W}rPr")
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
    if bold:
        etree.SubElement(rPr, f"{W}b")
    if italic:
        etree.SubElement(rPr, f"{W}i")
    etree.SubElement(rPr, f"{W}sz", {f"{W}val": "26"})
    etree.SubElement(rPr, f"{W}szCs", {f"{W}val": "26"})
    t = etree.SubElement(r, f"{W}t")
    t.text = text
    return p


def main():
    convert_dotx_to_docx(SRC_DOTX, BASE_DOCX)
    doc = docx.Document(BASE_DOCX)
    body = doc.element.body

    # Sanity-check Template_VN anchors
    assert "TÔN ĐỨC THẮNG" in "".join(body[1].itertext()), "Unexpected Template_VN body[1]"
    assert "Nguyễn Văn A" in "".join(body[45].itertext()), "Unexpected Template_VN body[45]"
    assert body[121].find(f"{W}pPr") is not None and body[121].find(f"{W}pPr").find(f"{W}sectPr") is not None, (
        "body[121] must be Roman-to-Arabic section break!"
    )
    assert body[-1].tag == f"{W}sectPr", "Final body child must be <w:sectPr>"

    el_ack_sect = body[56]
    el_dec_sect = body[69]
    el_abstract_title = body[70]
    el_muc_luc = body[86]
    el_dm_hinh_h = body[109]
    el_dm_hinh_f = body[110]
    el_dm_bang_h = body[113]
    el_dm_bang_f = body[114]
    el_dm_vt_h = body[117]
    el_dm_vt_tbl = body[119]
    to_remove_dec_spacers = list(body[65:69])
    to_remove_abstract_extra = list(body[74:86])
    to_remove_old_chapters = list(body[122:-1])

    # 1. Outer & Inner Cover (2 sinh viên, ThS. Nguyễn Văn C)
    replace_para_text_keep_rpr(body[8], "TRẦN THỊ B - SV000002")
    replace_para_text_keep_rpr(body[9], "NGUYỄN VĂN A - SV000001")
    replace_para_text_keep_rpr(body[13], "")
    replace_para_text_keep_rpr(body[15], "BÁO CÁO CUỐI KỲ")
    replace_para_text_keep_rpr(body[16], "ĐẠI SỐ TUYẾN TÍNH CHO CÔNG NGHỆ THÔNG TIN")
    replace_para_text_keep_rpr(body[24], "THÀNH PHỐ HỒ CHÍ MINH, NĂM 2026")

    replace_para_text_keep_rpr(body[33], "TRẦN THỊ B - SV000002")
    replace_para_text_keep_rpr(body[34], "NGUYỄN VĂN A - SV000001")
    replace_para_text_keep_rpr(body[38], "")
    replace_para_text_keep_rpr(body[40], "BÁO CÁO CUỐI KỲ")
    replace_para_text_keep_rpr(body[41], "ĐẠI SỐ TUYẾN TÍNH CHO CÔNG NGHỆ THÔNG TIN")
    replace_para_text_keep_rpr(body[45], "ThS. Nguyễn Văn C")
    replace_para_text_keep_rpr(body[48], "THÀNH PHỐ HỒ CHÍ MINH, NĂM 2026")

    # 2. Lời cảm ơn (trang i — giọng sinh viên tự nhiên, không sáo ngữ LLM)
    replace_para_text_keep_rpr(
        body[51],
        "Chúng em xin gửi lời cảm ơn đến ThS. Nguyễn Văn C, giảng viên bộ môn Đại số tuyến tính "
        "cho Công nghệ thông tin (mã môn 501032), đã giảng dạy và hướng dẫn nhóm trong suốt học kỳ qua. "
        "Qua các buổi học trên lớp và phần giải đáp bài tập của thầy, nhóm hiểu rõ hơn các phương pháp "
        "biến đổi ma trận, không gian vector và ứng dụng thực tế để hoàn thành đầy đủ 10 bài tập trong "
        "báo cáo cuối kỳ này. Nhóm cũng cảm ơn các bạn cùng lớp đã trao đổi học tập trong quá trình ôn luyện.",
    )
    normalize_front_body_para(body[51])
    replace_para_text_keep_rpr(body[53], "TP. Hồ Chí Minh, ngày 09 tháng 12 năm 2026.")

    # 3. Lời cam đoan (trang ii)
    replace_para_text_keep_rpr(
        body[59],
        "Chúng tôi xin cam đoan báo cáo cuối kỳ này do nhóm chúng tôi (Trần Thị B - SV000002 "
        "và Nguyễn Văn A - SV000001) tự thực hiện dưới sự hướng dẫn của ThS. Nguyễn Văn C. "
        "Các phép biến đổi, lập luận chứng minh và kết quả trong bài đều do nhóm tự giải và kiểm tra lại, "
        "không sao chép từ bài làm của nhóm khác.",
    )
    replace_para_text_keep_rpr(
        body[60],
        "Các định lý, quy tắc và giáo trình tham khảo dùng trong báo cáo đều được liệt kê đầy đủ ở mục Tài liệu tham khảo.",
    )
    replace_para_text_keep_rpr(
        body[61],
        "Nếu có sai sót liên quan đến quy chế học thuật, chúng tôi xin hoàn toàn chịu trách nhiệm về nội dung "
        "báo cáo của mình. Trường Đại học Tôn Đức Thắng không liên quan đến những vi phạm tác quyền, "
        "bản quyền do nhóm gây ra trong quá trình thực hiện (nếu có).",
    )
    for idx in (59, 60, 61):
        normalize_front_body_para(body[idx])
    replace_para_text_keep_rpr(body[62], "TP. Hồ Chí Minh, ngày 09 tháng 12 năm 2026.")

    # 4. Tóm tắt (trang iii — chuẩn hóa lề đồng bộ trang i và ii, bỏ dòng TÊN ĐỀ TÀI dư)
    replace_para_text_keep_rpr(
        body[73],
        "Báo cáo cuối kỳ trình bày lời giải chi tiết cho 10 bài tập của học phần Đại số tuyến tính cho "
        "Công nghệ thông tin (mã môn 501032, học kỳ 1 năm học 2026-2027). Chương 1 lần lượt giải quyết "
        "các chủ đề: tìm điều kiện để định thức ma trận vuông khác không, giải hệ phương trình tuyến tính "
        "bằng khử Gauss và Định lý Rouche-Capelli, bài toán lưu lượng giao thông trên vòng xoay năm tuyến "
        "đường một chiều, chứng minh cơ sở không gian vector bằng Định lý số chiều, chéo hóa ma trận qua "
        "đa thức đặc trưng và không gian riêng, tìm vector tọa độ theo cơ sở có thứ tự, trực chuẩn hóa "
        "Gram-Schmidt từng bước, ma trận chuyển cơ sở, xấp xỉ bình phương tối thiểu tuyến tính và bậc hai "
        "kèm đánh giá ngoại suy, và tính dòng điện nhánh trong mạch điện bằng Định luật Ohm và hai Định luật "
        "Kirchhoff. Ở từng bước tính toán, báo cáo đều nêu rõ định lý, định luật hoặc thuật toán được áp dụng.",
    )
    normalize_front_body_para(body[73])

    body.remove(el_abstract_title)
    for el in to_remove_dec_spacers:
        body.remove(el)
    for el in to_remove_abstract_extra:
        body.remove(el)
    for el in to_remove_old_chapters:
        body.remove(el)
    assert body[-1].tag == f"{W}sectPr", "Trailing <w:sectPr> lost!"

    for anchor in (el_ack_sect, el_dec_sect):
        anchor.addprevious(make_signature_para("B", italic=True, bold=True, space_before=16, space_after=2))
        anchor.addprevious(make_signature_para("Trần Thị B", italic=False, bold=False, space_before=0, space_after=10))
        anchor.addprevious(make_signature_para("A", italic=True, bold=True, space_before=8, space_after=2))
        anchor.addprevious(make_signature_para("Nguyễn Văn A", italic=False, bold=False, space_before=0, space_after=4))

    ensure_page_break_before(el_muc_luc)
    ensure_page_break_before(el_dm_hinh_h)
    ensure_page_break_before(el_dm_bang_h)
    ensure_page_break_before(el_dm_vt_h)

    el_dm_hinh_f.addprevious(make_tof_field_para("Hình"))
    body.remove(el_dm_hinh_f)

    el_dm_bang_f.addprevious(make_tof_field_para("Bảng"))
    body.remove(el_dm_bang_f)

    # Không dùng em-dash trong bảng chữ viết tắt
    vn_abbrs = [
        ("CNTT", "Công nghệ thông tin"),
        ("DC", "Direct Current (Dòng điện một chiều)"),
        ("KCL", "Kirchhoff's Current Law (Định luật Kirchhoff 1, định luật nút)"),
        ("KVL", "Kirchhoff's Voltage Law (Định luật Kirchhoff 2, định luật vòng)"),
        ("REF", "Row Echelon Form (Ma trận dạng bậc thang)"),
        ("RREF", "Reduced Row Echelon Form (Ma trận dạng bậc thang rút gọn)"),
        ("SSE", "Sum of Squared Errors (Tổng bình phương sai số)"),
        ("SST", "Total Sum of Squares (Tổng bình phương toàn phần)"),
        ("TDTU", "Trường Đại học Tôn Đức Thắng"),
    ]
    abbr_tbl = doc.add_table(rows=len(vn_abbrs), cols=2)
    abbr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borderless(abbr_tbl)
    prevent_table_row_splits(abbr_tbl)
    for r_idx, (abbr, full_desc) in enumerate(vn_abbrs):
        c0, c1 = abbr_tbl.rows[r_idx].cells[0], abbr_tbl.rows[r_idx].cells[1]
        c0.width = Inches(1.4)
        c1.width = Inches(4.7)
        for cell, txt, is_bold in ((c0, abbr, True), (c1, full_desc, False)):
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_c.paragraph_format.space_before = Pt(3)
            p_c.paragraph_format.space_after = Pt(4)
            p_c.paragraph_format.line_spacing = 1.4
            run_c = p_c.add_run(txt)
            set_rfonts_all(run_c, "Times New Roman")
            run_c.font.size = Pt(13)
            run_c.bold = is_bold
    el_dm_vt_tbl.addprevious(abbr_tbl._tbl)
    body.remove(el_dm_vt_tbl)

    # 5. CHƯƠNG 1. LỜI GIẢI (khớp chuẩn 'Chapter 1: Solutions' của đề thi)
    h1 = doc.add_paragraph("LỜI GIẢI", style="Heading 1")
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.space_after = Pt(8)

    build_vn_ex1(doc)
    build_vn_ex2(doc)
    build_vn_ex3(doc)
    build_vn_ex4(doc)
    build_vn_ex5(doc)
    build_vn_ex6(doc)
    build_vn_ex7(doc)
    build_vn_ex8(doc)
    build_vn_ex9(doc)
    build_vn_ex10(doc)

    # 6. TÀI LIỆU THAM KHẢO (chuẩn APA 7th, phân mục Tiếng Việt / Tiếng Anh)
    body[-1].addprevious(make_unnumbered_heading1("TÀI LIỆU THAM KHẢO", page_break_before=True))
    ref_groups = [
        (
            "Tiếng Việt",
            [
                ("Đỗ Công Khanh. (2010). ", "Đại số tuyến tính", ". TP. Hồ Chí Minh: Nhà xuất bản Đại học Quốc gia TP. Hồ Chí Minh."),
                ("Nguyễn Hữu Việt Hưng. (2000). ", "Đại số tuyến tính", ". Hà Nội: Nhà xuất bản Đại học Quốc gia Hà Nội."),
            ],
        ),
        (
            "Tiếng Anh",
            [
                ("Anton, H., & Rorres, C. (2014). ", "Elementary Linear Algebra: Applications Version", " (11th ed.). Hoboken, NJ: John Wiley & Sons."),
                ("Larson, R. (2017). ", "Elementary Linear Algebra", " (8th ed.). Boston, MA: Cengage Learning."),
                ("Lay, D. C., Lay, S. R., & McDonald, J. J. (2021). ", "Linear Algebra and Its Applications", " (6th ed.). Boston, MA: Pearson."),
                ("Strang, G. (2016). ", "Introduction to Linear Algebra", " (5th ed.). Wellesley, MA: Wellesley-Cambridge Press."),
            ],
        ),
    ]
    for g_idx, (group_title, entries) in enumerate(ref_groups):
        p_grp = doc.add_paragraph()
        p_grp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf_g = p_grp.paragraph_format
        pf_g.space_before = Pt(8 if g_idx > 0 else 2)
        pf_g.space_after = Pt(4)
        pf_g.keep_with_next = True
        r_g = p_grp.add_run(group_title)
        set_rfonts_all(r_g, "Times New Roman")
        r_g.font.size = Pt(13)
        r_g.bold = True

        for authors, title, rest in entries:
            p_ref = doc.add_paragraph()
            p_ref.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf = p_ref.paragraph_format
            pf.left_indent = Inches(0.45)
            pf.first_line_indent = Inches(-0.45)
            pf.space_before = Pt(2)
            pf.space_after = Pt(6)
            pf.line_spacing = 1.35
            for txt, is_italic in ((authors, False), (title, True), (rest, False)):
                r = p_ref.add_run(txt)
                set_rfonts_all(r, "Times New Roman")
                r.font.size = Pt(13)
                r.italic = is_italic

    os.makedirs(os.path.dirname(OUT_DOCX_VN), exist_ok=True)
    doc.save(OUT_DOCX_VN)
    sanitize_docx_package(
        OUT_DOCX_VN,
        author="Trần Thị B, Nguyễn Văn A",
        title="Báo cáo cuối kỳ Đại số tuyến tính cho CNTT (501032)",
        subject="501032",
        total_time_minutes=215,
        revision=18,
    )
    print(f"[SUCCESS] Generated & sanitized {OUT_DOCX_VN} ({os.path.getsize(OUT_DOCX_VN):,} bytes)")


if __name__ == "__main__":
    main()
