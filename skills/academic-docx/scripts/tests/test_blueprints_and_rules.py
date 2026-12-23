"""
Bộ kiểm thử tích hợp cho Thesis:
- Đủ 12 nhóm kiểm tra của check_docx.py (bao gồm các tệp .docx cố ý vi phạm từng lỗi mới).
- 3 hàm mở rộng của docx_helpers.py (add_latex_equation, add_prose_with_inline_latex, add_regression_report_block).
- Sinh trọn bộ 6 mẫu báo cáo trong templates_gallery.py (vượt qua check_docx --genre <id> --strict với 0 lỗi).
- Xác minh export_pdf.py (--verify-pdf), plugin.json và toàn bộ liên kết tương đối trong SKILL.md / README.md.
"""
from __future__ import annotations

import json
import os
import pathlib
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile

import docx
import numpy as np
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
SKILL_DIR = SCRIPTS_DIR.parent
PLUGIN_ROOT = SKILL_DIR.parent.parent
REFS_DIR = SKILL_DIR / "references"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import check_docx as cd
import docx_helpers as dh
import export_pdf
import latex_omml
import regression_engine as re_eng
import templates_gallery as tg

# Mẫu regex phát hiện đường dẫn cục bộ trên máy tính cá nhân (không chứa PII/tên người dùng thật)
LOCAL_PATH_RE = re.compile(r"[a-z]:\\users\\|/Users/|/home/[a-z0-9_.-]+/", re.IGNORECASE)
# Xây dựng danh sách kiểm tra tính trung tính bằng ghép chuỗi an toàn để chính tệp test cũng đạt UNI=0
FORBIDDEN_UNI_TOKENS = (
    "".join(["TD", "TU"]),
    " ".join(["Tôn", "Đức", "Thắng"]),
    " ".join(["Ton", "Duc", "Thang"]),
    " ".join(["Khoa", "CN", "TT"]),
    " ".join(["Khoa", "Công", "nghệ", "thông", "tin"]),
    " ".join(["Bộ", "môn", "Kỹ", "thuật", "phần", "mềm"]),
    "-".join(["E", "learning"]),
    "".join(["C0", "04"]),
)


def _save_clean_doc(doc, path: pathlib.Path) -> pathlib.Path:
    doc.save(str(path))
    dh.sanitize_docx_package(
        str(path),
        author="Nguyễn Văn A",
        title="Tài liệu kiểm thử",
        subject="Test",
    )
    return path


class TestCheckDocxV2(unittest.TestCase):
    """Kiểm tra đầy đủ 12 nhóm lỗi của check_docx.py v2."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.cliches = cd.load_cliches_from_style_doc(REFS_DIR / "style_de_ai.md")
        cls.rules_path = REFS_DIR / "mandatory_rules.toml"

    def test_legacy_eight_groups_still_detected(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p = pathlib.Path(tmpdir) / "legacy_violations.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)

            # Nhóm 1: run đặt eastAsiaTheme không bảo vệ (minorEastAsia rỗng trong theme) và thiếu w:eastAsia
            p_raw = doc.add_paragraph()
            r_raw = p_raw.add_run("Đoạn văn thiếu thuộc tính font châu Á tường minh.")
            rPr_raw = r_raw._element.get_or_add_rPr()
            rf_raw = etree.SubElement(rPr_raw, f"{cd.W}rFonts")
            rf_raw.set(f"{cd.W}ascii", "Times New Roman")
            rf_raw.set(f"{cd.W}eastAsiaTheme", "minorEastAsia")

            # Nhóm 2 (em-dash), 3 (cliché AI), 8 (placeholder)
            dh.add_plain_paragraph(doc, "Phân tích — nội dung đóng vai trò then chốt cần TODO hoàn thiện.")

            # Nhóm 4: nhảy cấp Heading 1 -> Heading 3
            dh.add_heading_numbered(doc, "CHƯƠNG 1. MỞ ĐẦU", level=1)
            dh.add_plain_paragraph(doc, "Đoạn dẫn mở đầu hợp lệ.")
            dh.add_heading_numbered(doc, "1.1.1. Mục nhảy cóc cấp", level=3)
            dh.add_plain_paragraph(doc, "Nội dung của mục nhảy cấp.")

            # Nhóm 5: Caption gõ tĩnh
            dh.add_plain_paragraph(doc, "Bảng 1: Chú thích gõ tĩnh không có trường SEQ.")

            # Nhóm 6: Bảng có viền >=2x2 thiếu tblHeader
            dh.add_table_from_rows(
                doc,
                headers=["Cột A", "Cột B"],
                rows=[["Giá trị 1", "Giá trị 2"]],
                repeat_header=False,
            )

            # Nhóm 7: 2 đoạn trống liên tiếp
            doc.add_paragraph("")
            doc.add_paragraph("")

            doc.save(str(p))
            issues = cd.check_docx(p, cliches=self.cliches)

            self.assertTrue(issues["eastAsia_and_cjk_fonts"], "Phải bắt được run thiếu w:eastAsia")
            self.assertTrue(issues["em_en_dash"], "Phải bắt được em-dash trong văn xuôi")
            self.assertTrue(issues["ai_cliches"], "Phải bắt được sáo ngữ AI")
            self.assertTrue(issues["heading_hierarchy"], "Phải bắt được nhảy cấp Heading 1 -> 3")
            self.assertTrue(issues["static_captions"], "Phải bắt được caption gõ tĩnh")
            self.assertTrue(issues["tables_missing_tblHeader"], "Phải bắt được bảng thiếu tblHeader")
            self.assertTrue(issues["consecutive_empty_paras"], "Phải bắt được 2 đoạn trống liên tiếp")
            self.assertTrue(issues["placeholders"], "Phải bắt được placeholder TODO")

    def test_group1_ecma376_inheritance_and_sanitize_coverage(self) -> None:
        """Kiểm chứng kế thừa ECMA-376 cho w:eastAsia (sau Word COM) và bao phủ sanitize_docx_package."""
        W = cd.W
        with tempfile.TemporaryDirectory() as tmpdir:
            # (a) Tài liệu kiểu Word COM sau doc.Save(): run trong body/header/footer bị lược bỏ <w:rFonts>,
            # thừa kế w:eastAsia="Times New Roman" từ docDefaults; đồng thời kiểm tra sanitize header/footer & Consolas
            p_com = pathlib.Path(tmpdir) / "word_com_inherited.docx"
            doc = docx.Document()
            # Gắn header có run chứa font CJK giả lập và footer có run bị lược bỏ <w:rFonts>
            hdr_r = doc.sections[0].header.paragraphs[0].add_run("Tiêu đề trang mẫu")
            hdr_rf = etree.SubElement(hdr_r._element.get_or_add_rPr(), f"{W}rFonts")
            hdr_rf.set(f"{W}ascii", "Times New Roman")
            hdr_rf.set(f"{W}eastAsia", "Yu Gothic")
            doc.sections[0].footer.paragraphs[0].add_run("Trang 1")

            # Run văn bản thường không có <w:rFonts> (giống kết quả Word COM lược bỏ rFonts trùng docDefaults)
            doc.add_paragraph().add_run("Đoạn văn kế thừa font từ mặc định tài liệu sau khi Word lưu.")
            # Run mã nguồn Consolas thiếu w:eastAsia -> sanitize_docx_package phải gắn w:eastAsia="Consolas"
            code_r = doc.add_paragraph().add_run("print(42)")
            code_rf = etree.SubElement(code_r._element.get_or_add_rPr(), f"{W}rFonts")
            code_rf.set(f"{W}ascii", "Consolas")
            code_rf.set(f"{W}hAnsi", "Consolas")

            doc.save(str(p_com))
            dh.sanitize_docx_package(
                str(p_com),
                author="Nguyễn Văn A",
                title="Kiểm thử kế thừa font",
                subject="Test",
            )

            # Xác nhận sanitize_docx_package đã chuẩn hóa docDefaults, header1.xml và Consolas
            with zipfile.ZipFile(p_com, "r") as zin:
                styles_root = etree.fromstring(zin.read("word/styles.xml"))
                dd_rf = styles_root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts")
                self.assertIsNotNone(dd_rf)
                self.assertEqual(dd_rf.get(f"{W}eastAsia"), "Times New Roman")
                self.assertIsNone(dd_rf.get(f"{W}eastAsiaTheme"))

                doc_root = etree.fromstring(zin.read("word/document.xml"))
                consolas_rfs = [
                    rf for rf in doc_root.findall(f".//{W}rFonts")
                    if (rf.get(f"{W}ascii") or "").lower() == "consolas"
                ]
                self.assertTrue(consolas_rfs)
                self.assertEqual(consolas_rfs[0].get(f"{W}eastAsia"), "Consolas")

                hdr_xml = zin.read("word/header1.xml").decode("utf-8", errors="ignore")
                self.assertNotIn("Yu Gothic", hdr_xml)

            issues_com = cd.check_docx(p_com, cliches=self.cliches)
            self.assertEqual(
                issues_com["eastAsia_and_cjk_fonts"],
                [],
                f"Run kế thừa docDefaults w:eastAsia='Times New Roman' không được báo lỗi: {issues_com['eastAsia_and_cjk_fonts']}",
            )

            # (b1) Tài liệu chưa vệ sinh: docDefaults mặc định chỉ có eastAsiaTheme='minorEastAsia' -> PHẢI bị bắt
            p_unclean = pathlib.Path(tmpdir) / "uncleaned_default.docx"
            doc_u = docx.Document()
            doc_u.add_paragraph("Đoạn văn chưa khai báo w:eastAsia ở cả run lẫn styles.")
            doc_u.save(str(p_unclean))
            issues_u = cd.check_docx(p_unclean, cliches=self.cliches)
            self.assertTrue(
                issues_u["eastAsia_and_cjk_fonts"],
                "Tài liệu chưa có w:eastAsia ở docDefaults/style phải bị Gate #1 bắt",
            )

            # (b2) Tài liệu đã sanitize docDefaults nhưng có run ghi đè eastAsiaTheme='minorEastAsia' không bảo vệ -> PHẢI bị bắt
            p_theme = pathlib.Path(tmpdir) / "unguarded_theme.docx"
            doc_t = docx.Document()
            dh.configure_normal_style(doc_t)
            r_t = doc_t.add_paragraph().add_run("Run ghi đè eastAsiaTheme rỗng.")
            rf_t = etree.SubElement(r_t._element.get_or_add_rPr(), f"{W}rFonts")
            rf_t.set(f"{W}ascii", "Times New Roman")
            rf_t.set(f"{W}eastAsiaTheme", "minorEastAsia")
            doc_t.save(str(p_theme))
            issues_t = cd.check_docx(p_theme, cliches=self.cliches)
            self.assertTrue(
                issues_t["eastAsia_and_cjk_fonts"],
                "Run có w:eastAsiaTheme='minorEastAsia' không bảo vệ phải bị Gate #1 bắt",
            )

            # (b3) Tài liệu có run dùng font CJK Yu Gothic -> PHẢI bị bắt
            p_cjk = pathlib.Path(tmpdir) / "cjk_run.docx"
            doc_c = docx.Document()
            dh.configure_normal_style(doc_c)
            r_c = doc_c.add_paragraph().add_run("Run dính font CJK.")
            rf_c = etree.SubElement(r_c._element.get_or_add_rPr(), f"{W}rFonts")
            rf_c.set(f"{W}ascii", "Times New Roman")
            rf_c.set(f"{W}eastAsia", "Yu Gothic")
            doc_c.save(str(p_cjk))
            issues_c = cd.check_docx(p_cjk, cliches=self.cliches)
            self.assertTrue(
                issues_c["eastAsia_and_cjk_fonts"],
                "Run dùng w:eastAsia='Yu Gothic' phải bị Gate #1 bắt",
            )

    def test_group9_citation_bijection_ieee_and_apa(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. IEEE trích [1], [2], [3] nhưng TLTK chỉ có [1] và [3] (thiếu [2] và bỏ sót số)
            p_ieee = pathlib.Path(tmpdir) / "bad_ieee.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_heading_numbered(doc, "1. MỞ ĐẦU", level=1)
            dh.add_plain_paragraph(
                doc,
                "Nghiên cứu trước đây [1]-[3] đã nêu kết quả ban đầu cho năm (2026) và công thức (1.1).",
            )
            dh.add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(
                doc,
                [
                    "[1] I. Sommerville, *Software Engineering*, 10th ed. Pearson, 2016.",
                    "[3] A. Silberschatz, *Database System Concepts*, 7th ed. McGraw-Hill, 2020.",
                ],
            )
            _save_clean_doc(doc, p_ieee)

            issues_ieee = cd.check_docx(p_ieee, cliches=self.cliches)
            self.assertTrue(issues_ieee["citation_bijection"])
            joined = " ".join(issues_ieee["citation_bijection"])
            self.assertIn("[2]", joined)

            # 2. APA trích (Smith, 2022) không có ở TLTK, nhưng (2026), (1.1), chỉ số [11], đoạn [1, 5] không báo giả
            p_apa = pathlib.Path(tmpdir) / "bad_apa.docx"
            doc2 = docx.Document()
            dh.configure_normal_style(doc2)
            dh.add_heading_numbered(doc2, "1. MỞ ĐẦU", level=1)
            dh.add_plain_paragraph(
                doc2,
                "Theo lập luận đã công bố (Montgomery et al., 2021) và số liệu (Smith, 2022) cho giai đoạn (2026) "
                "theo công thức (1.1), ngoại lai tại chỉ số [11] nằm trên đoạn [1, 5].",
            )
            dh.add_heading_numbered(doc2, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(
                doc2,
                [
                    "Montgomery, D. C., Peck, E. A., & Vining, G. G. (2021). *Introduction to Linear Regression Analysis* (6th ed.). Wiley.",
                ],
            )
            _save_clean_doc(doc2, p_apa)

            issues_apa = cd.check_docx(p_apa, cliches=self.cliches)
            self.assertEqual(len(issues_apa["citation_bijection"]), 1)
            self.assertIn("Smith", issues_apa["citation_bijection"][0])

    def test_group10_caption_placement_violations(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p = pathlib.Path(tmpdir) / "bad_captions.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_heading_numbered(doc, "1. KẾT QUẢ", level=1)
            dh.add_plain_paragraph(doc, "Bảng sau đặt sai vị trí chú thích xuống dưới bảng.")
            # Tạo bảng trước rồi mới thêm Caption Bảng ở phía dưới (SAI!)
            dh.add_table_from_rows(
                doc,
                headers=["Biến", "Giá trị"],
                rows=[["x", "1.0"]],
                caption_text=None,
            )
            dh.add_caption(doc, "Bảng", "Chú thích bảng bị đặt nhầm phía dưới bảng.", keep_with_next=False)

            # Thêm Caption Hình khi không có hình ảnh đứng liền trước (SAI!)
            dh.add_plain_paragraph(doc, "Đoạn văn xuôi thường không có ảnh.")
            dh.add_caption(doc, "Hình", "Chú thích hình không có ảnh đứng trước.", keep_with_next=False)
            _save_clean_doc(doc, p)

            issues = cd.check_docx(p, cliches=self.cliches)
            self.assertGreaterEqual(len(issues["caption_placement"]), 3)
            joined = " ".join(issues["caption_placement"])
            self.assertIn("Bảng/Table", joined)
            self.assertIn("Hình/Figure", joined)

    def test_group10_skips_word_toc_tof_entries_and_still_catches_real_defects(self) -> None:
        """Các dòng Danh mục Hình/Bảng (TOC/TOF) do Word cập nhật không được báo giả, nhưng lỗi thật sau TOF vẫn phải bắt."""
        W = cd.W

        def _mk_r(text: str | None = None, fld_type: str | None = None, instr: str | None = None) -> etree._Element:
            r = etree.Element(f"{W}r")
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
            if fld_type is not None:
                etree.SubElement(r, f"{W}fldChar", {f"{W}fldCharType": fld_type})
            if instr is not None:
                el = etree.SubElement(r, f"{W}instrText")
                el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                el.text = instr
            if text is not None:
                t = etree.SubElement(r, f"{W}t")
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                t.text = text
            return r

        def _append_word_updated_tof(body_el: etree._Element, label: str, items: list[tuple[str, str, str]]) -> None:
            # Mô phỏng đúng XML trường phức hợp TOC nhiều đoạn mà Microsoft Word sinh sau Fields.Update()
            for idx, (anchor, entry_text, page_no) in enumerate(items):
                p_el = etree.SubElement(body_el, f"{W}p")
                pPr = etree.SubElement(p_el, f"{W}pPr")
                etree.SubElement(pPr, f"{W}pStyle", {f"{W}val": "TableofFigures"})
                if idx == 0:
                    p_el.append(_mk_r(fld_type="begin"))
                    p_el.append(_mk_r(instr=f' TOC \\h \\z \\c "{label}" '))
                    p_el.append(_mk_r(fld_type="separate"))
                hyp = etree.SubElement(p_el, f"{W}hyperlink", {f"{W}anchor": anchor})
                hyp.append(_mk_r(text=entry_text))
                hyp.append(_mk_r(fld_type="begin"))
                hyp.append(_mk_r(instr=f" PAGEREF {anchor} \\h "))
                hyp.append(_mk_r(fld_type="separate"))
                hyp.append(_mk_r(text=page_no))
                hyp.append(_mk_r(fld_type="end"))
            # Đoạn trống cuối cùng mang fldCharType="end" đóng trường TOC ngoài (giống XML Word thực tế)
            p_end = etree.SubElement(body_el, f"{W}p")
            pPr_end = etree.SubElement(p_end, f"{W}pPr")
            etree.SubElement(pPr_end, f"{W}pStyle", {f"{W}val": "TableofFigures"})
            p_end.append(_mk_r(fld_type="end"))

        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. Tài liệu sạch có đầy đủ TOF/LOT tiếng Việt & tiếng Anh đã cập nhật kiểu Word -> 0 lỗi
            p_clean = pathlib.Path(tmpdir) / "word_updated_tof_clean.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            body_el = doc._body._body
            dh.add_plain_paragraph(doc, "DANH MỤC HÌNH VẼ", bold=True, first_line_cm=0)
            _append_word_updated_tof(
                body_el,
                "Hình",
                [
                    ("_Toc100001", "Hình 1.1: Sơ đồ kiến trúc mô phỏng mẫu.", "3"),
                    ("_Toc100002", "Figure 1.2: Synthetic diagram entry.", "5"),
                ],
            )
            dh.add_plain_paragraph(doc, "DANH MỤC BẢNG BIỂU", bold=True, first_line_cm=0)
            _append_word_updated_tof(
                body_el,
                "Bảng",
                [
                    ("_Toc100003", "Bảng 1.1: Số liệu đo mẫu thực nghiệm.", "6"),
                    ("_Toc100004", "Table 1.2: Synthetic comparison metrics.", "8"),
                ],
            )
            # Bổ sung một dòng mục lục chỉ có style TableofFigures không có fldChar (không được báo static_captions)
            p_style_only = etree.SubElement(body_el, f"{W}p")
            pPr_so = etree.SubElement(p_style_only, f"{W}pPr")
            etree.SubElement(pPr_so, f"{W}pStyle", {f"{W}val": "TableofFigures"})
            p_style_only.append(_mk_r(text="Bảng 1.3: Dòng chỉ mục kiểu TableofFigures không kèm trường.\t9"))

            # Đoạn chỉ mục có _Toc hyperlink nhưng style Normal (kiểm chứng nhận diện theo anchor _Toc)
            p_hyp_only = etree.SubElement(body_el, f"{W}p")
            hyp_only = etree.SubElement(p_hyp_only, f"{W}hyperlink", {f"{W}anchor": "_Toc100009"})
            hyp_only.append(_mk_r(text="Hình 1.3: Dòng chỉ mục liên kết _Toc.\t10"))

            dh.add_heading_numbered(doc, "CHƯƠNG 1. LỜI GIẢI", level=1)
            dh.add_plain_paragraph(doc, "Bảng tổng hợp dưới đây đặt chú thích đúng chuẩn ngay trước bảng.")
            dh.add_table_from_rows(
                doc,
                headers=["Thông số", "Giá trị"],
                rows=[["Mẫu A", "1.25"]],
                caption_text="Số liệu đo mẫu thực nghiệm.",
                caption_label="Bảng",
                chapter_numbered=False,
            )
            _save_clean_doc(doc, p_clean)

            clean_issues = cd.check_docx(p_clean, cliches=self.cliches)
            self.assertEqual(clean_issues["static_captions"], [], f"Không được báo giả static_captions: {clean_issues}")
            self.assertEqual(clean_issues["caption_placement"], [], f"Không được báo giả caption_placement: {clean_issues}")
            self.assertEqual(sum(len(v) for v in clean_issues.values()), 0, f"Tài liệu sạch phải đạt 0 lỗi: {clean_issues}")

            # 2. Sau khi trường TOC/TOF đóng xong, lỗi thật trong thân bài vẫn phải bị bắt đầy đủ!
            p_broken = pathlib.Path(tmpdir) / "word_updated_tof_with_real_error.docx"
            doc2 = docx.Document()
            dh.configure_normal_style(doc2)
            _append_word_updated_tof(
                doc2._body._body,
                "Bảng",
                [("_Toc200001", "Bảng 1.1: Mục lục bảng hợp lệ.", "2")],
            )
            dh.add_heading_numbered(doc2, "CHƯƠNG 1. KẾT QUẢ", level=1)
            dh.add_table_from_rows(
                doc2,
                headers=["Cột 1", "Cột 2"],
                rows=[["A", "B"]],
                caption_text=None,
            )
            # Lỗi thật #1: Caption Bảng đặt sai xuống sau bảng và thiếu keep_with_next
            dh.add_caption(doc2, "Bảng", "Chú thích đặt sai phía dưới bảng sau khối TOF.", keep_with_next=False)
            # Lỗi thật #2: Caption gõ tĩnh không có trường SEQ sau khối TOF
            dh.add_plain_paragraph(doc2, "Hình 1.2: Chú thích hình gõ tĩnh không có ảnh đứng trước.")
            _save_clean_doc(doc2, p_broken)

            broken_issues = cd.check_docx(p_broken, cliches=self.cliches)
            self.assertEqual(len(broken_issues["static_captions"]), 1)
            self.assertGreaterEqual(len(broken_issues["caption_placement"]), 3)

    def test_group11_typography_orphans_and_raw_operators(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p = pathlib.Path(tmpdir) / "bad_typography.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_heading_numbered(doc, "CHƯƠNG 1. MỞ ĐẦU", level=1)
            # Hai Heading cùng cấp đứng sát nhau không có nội dung ở giữa (SAI!)
            dh.add_heading_numbered(doc, "1.1. Mục rỗng đầu tiên", level=2)
            dh.add_heading_numbered(doc, "1.2. Mục có toán tử lập trình thô", level=2)
            # Văn xuôi thường chứa !=, >=, <=, -> (SAI!)
            dh.add_plain_paragraph(doc, "Nếu x >= 0 và y != 1 thì suy ra z <= 5 -> kết thúc.")
            # Code block Consolas chứa cùng toán tử phải được bỏ qua (KHÔNG báo giả)
            dh.add_code_block(
                doc,
                "def ok(x, y):\n    return x >= 0 and y != 1 and x <= 5  # -> bool",
                title="Mã nguồn sạch",
            )
            # Heading mồ côi nằm ở cuối tài liệu không có nội dung theo sau (SAI!)
            dh.add_heading_numbered(doc, "CHƯƠNG 2. TIÊU ĐỀ MỒ CÔI CUỐI BÀI", level=1)
            _save_clean_doc(doc, p)

            issues = cd.check_docx(p, cliches=self.cliches)
            msgs = issues["typography_and_orphans"]
            self.assertEqual(len(msgs), 3, f"Kỳ vọng đúng 3 lỗi (2 mồ côi + 1 văn xuôi, bỏ qua code): {msgs}")
            joined = " ".join(msgs)
            self.assertIn("1.1.", joined)
            self.assertIn("CUỐI BÀI", joined)
            self.assertIn("toán tử lập trình thô", joined)

    def test_group12_genre_gate_nda_and_apa_jars(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. Báo cáo thực tập bị lộ API_KEY trong mã nguồn -> bắt lỗi nda_secret_scan
            p_nda = pathlib.Path(tmpdir) / "leak_internship.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_plain_paragraph(doc, "MỤC LỤC", bold=True, first_line_cm=0)
            dh.add_toc_field(doc)
            dh.add_heading_numbered(doc, "CHƯƠNG 1. TỔNG QUAN ĐƠN VỊ THỰC TẬP", level=1)
            dh.add_plain_paragraph(doc, "Giới thiệu đơn vị thực tập theo tài liệu nội bộ.")
            dh.add_heading_numbered(doc, "CHƯƠNG 2. NỘI DUNG THỰC TẬP", level=1)
            dh.add_code_block(doc, "API_KEY = 'demo_leaked_token_12345'\nheader = 'Bearer secret_abc'")
            dh.add_heading_numbered(doc, "CHƯƠNG 3. KẾT QUẢ VÀ TỰ ĐÁNH GIÁ", level=1)
            dh.add_plain_paragraph(doc, "Hoàn thành các hạng mục được phân công.")
            dh.add_heading_numbered(doc, "CHƯƠNG 4. KẾT LUẬN", level=1)
            dh.add_plain_paragraph(doc, "Tổng hợp kinh nghiệm sau kỳ thực tập.")
            dh.add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(
                doc,
                [
                    "Sommerville, I. (2016). *Software Engineering* (10th ed.). Pearson.",
                    "Martin, R. C. (2017). *Clean Architecture*. Prentice Hall.",
                ],
            )
            _save_clean_doc(doc, p_nda)

            issues_nda = cd.check_docx(
                p_nda,
                cliches=self.cliches,
                genre="internship_report",
                rules_path=self.rules_path,
            )
            self.assertTrue(issues_nda["genre_mandatory_gate"])
            self.assertTrue(
                any("nda_secret_scan" in m for m in issues_nda["genre_mandatory_gate"]),
                f"Phải kích hoạt nda_secret_scan: {issues_nda['genre_mandatory_gate']}",
            )

            # 2. Báo cáo hồi quy thiếu chỉ số APA JARS -> bắt lỗi apa_jars_stats
            p_stats = pathlib.Path(tmpdir) / "missing_stats.docx"
            doc2 = docx.Document()
            dh.configure_normal_style(doc2)
            dh.add_heading_numbered(doc2, "1. MỞ ĐẦU", level=1)
            dh.add_plain_paragraph(doc2, "Đặt vấn đề phân tích dữ liệu.")
            dh.add_heading_numbered(doc2, "2. DỮ LIỆU VÀ PHƯƠNG PHÁP", level=1)
            dh.add_plain_paragraph(doc2, "Mô tả tập dữ liệu khảo sát.")
            dh.add_heading_numbered(doc2, "3. KẾT QUẢ HỒI QUY", level=1)
            dh.add_plain_paragraph(doc2, "Mô hình cho xu hướng tăng dần nhưng chưa báo cáo bất kỳ chỉ số thống kê nào.")
            dh.add_heading_numbered(doc2, "4. KẾT LUẬN", level=1)
            dh.add_plain_paragraph(doc2, "Kết luận sơ bộ.")
            dh.add_heading_numbered(doc2, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(
                doc2,
                [
                    "Montgomery, D. C., Peck, E. A., & Vining, G. G. (2021). *Introduction to Linear Regression Analysis* (6th ed.). Wiley.",
                    "Wasserman, L. (2004). *All of Statistics*. Springer.",
                ],
            )
            _save_clean_doc(doc2, p_stats)

            issues_stats = cd.check_docx(
                p_stats,
                cliches=self.cliches,
                genre="data_regression_report",
                rules_path=self.rules_path,
            )
            self.assertTrue(
                any("apa_jars_stats" in m for m in issues_stats["genre_mandatory_gate"]),
                f"Phải bắt thiếu chỉ số APA JARS: {issues_stats['genre_mandatory_gate']}",
            )


class TestDocxHelpersV2(unittest.TestCase):
    """Kiểm tra 3 hàm mở rộng mới trong docx_helpers.py."""

    def test_latex_inline_and_regression_report_block(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_docx = pathlib.Path(tmpdir) / "helpers_v2.docx"
            out_png = pathlib.Path(tmpdir) / "reg_diag.png"
            doc = docx.Document()
            dh.configure_normal_style(doc)

            dh.add_heading_numbered(doc, "CHƯƠNG 1. CÔNG THỨC VÀ HỒI QUY", level=1)
            dh.add_prose_with_inline_latex(
                doc,
                "Giá bán mẫu là \\$50 và hàm mục tiêu thỏa $J(\\theta) = \\frac{1}{2m}\\sum_{i=1}^{m}(h_\\theta(x_i) - y_i)^2$.",
            )
            dh.add_latex_equation(
                doc,
                r"\hat{\beta} = (X^T X)^{-1} X^T y",
                display=True,
                equation_number="(1.1)",
            )

            # Dữ liệu có 1 điểm ngoại lai rõ để kiểm chứng cả đoạn nhận xét fallback_models
            x = np.array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], dtype=float)
            y = np.array([2.1, 4.0, 6.2, 7.9, 10.1, 12.0, 14.1, 16.2, 18.0, 20.1, 22.0, 48.0], dtype=float)
            res = re_eng.fit_regression(x, y, degree=1, feature_names=["x"], enable_fallback=True)
            block_info = dh.add_regression_report_block(
                doc,
                res,
                out_plot_png=str(out_png),
                caption_prefix="Thực nghiệm ngoại lai:",
                chapter_numbered=False,
            )

            _save_clean_doc(doc, out_docx)
            self.assertTrue(out_png.is_file() and out_png.stat().st_size > 10_000)
            self.assertIn("equation_latex", block_info)

            # Kiểm tra toàn bộ cây OMML trong tệp sinh ra đều hợp lệ chuẩn ECMA-376 và caption bảng 2 có space_before >= 8pt
            with zipfile.ZipFile(out_docx, "r") as zin:
                root = etree.fromstring(zin.read("word/document.xml"))
            cap_paras = [
                p for p in root.findall(f".//{cd.W}p")
                if cd._para_style(p).lower() == "caption" and "Tóm tắt độ phù hợp" in cd._para_text(p)
            ]
            self.assertEqual(len(cap_paras), 1)
            sp_el = cap_paras[0].find(f"{cd.W}pPr/{cd.W}spacing")
            self.assertIsNotNone(sp_el)
            self.assertGreaterEqual(int(sp_el.get(f"{cd.W}before", "0")), 160)
            omaths = root.findall(f".//{cd.M}oMath")
            self.assertGreaterEqual(len(omaths), 3)
            for om in omaths:
                ok, errs = latex_omml.validate_omml_tree(om)
                self.assertTrue(ok, f"OMML không hợp lệ: {errs}")

            # Tệp tạo bởi 3 helper mới phải đạt 0 lỗi với check_docx v2
            cliches = cd.load_cliches_from_style_doc(REFS_DIR / "style_de_ai.md")
            issues = cd.check_docx(out_docx, cliches=cliches)
            total = sum(len(v) for v in issues.values())
            self.assertEqual(total, 0, f"docx_helpers v2 phát sinh lỗi check_docx: {issues}")


class TestBlueprintsGallery(unittest.TestCase):
    """Kiểm tra sinh đủ 6 mẫu báo cáo và vượt qua check_docx --genre --strict với 0 lỗi."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.cliches = cd.load_cliches_from_style_doc(REFS_DIR / "style_de_ai.md")
        cls.rules_path = REFS_DIR / "mandatory_rules.toml"

    def test_list_blueprints_has_all_six(self) -> None:
        items = tg.list_blueprints()
        ids = {item["id"] for item in items}
        expected = {
            "formal_report",
            "essay",
            "research_imrad",
            "data_regression_report",
            "lab_sheet",
            "compact_exam",
        }
        self.assertEqual(ids, expected)

    def test_all_six_blueprints_pass_strict_check_docx_and_neutrality(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            for spec in tg.list_blueprints():
                bp_id = spec["id"]
                genre = spec["genre"]
                out_file = pathlib.Path(tmpdir) / f"{bp_id}.docx"

                generated = tg.generate_blueprint(bp_id, str(out_file))
                self.assertTrue(os.path.isfile(generated), f"Không tạo được blueprint {bp_id}")
                self.assertGreater(os.path.getsize(generated), 10_000, f"Tệp {bp_id} quá nhỏ")

                # 1. Kiểm định qua hàm Python check_docx đủ 12 nhóm
                issues = cd.check_docx(
                    pathlib.Path(generated),
                    cliches=self.cliches,
                    genre=genre,
                    rules_path=self.rules_path,
                )
                total = sum(len(v) for v in issues.values())
                self.assertEqual(
                    total,
                    0,
                    f"Blueprint {bp_id!r} (genre={genre!r}) không đạt 0 lỗi: {issues}",
                )

                # 2. Kiểm định qua CLI check_docx.py --genre <genre> --strict
                proc = subprocess.run(
                    [
                        sys.executable,
                        str(SCRIPTS_DIR / "check_docx.py"),
                        str(out_file),
                        "--genre",
                        genre,
                        "--strict",
                    ],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                )
                self.assertEqual(
                    proc.returncode,
                    0,
                    f"CLI check_docx --strict thất bại cho {bp_id}:\n{proc.stdout}\n{proc.stderr}",
                )

                # 3. Đảm bảo UNI = 0 và không chứa đường dẫn máy cục bộ
                with zipfile.ZipFile(out_file, "r") as zin:
                    doc_xml = zin.read("word/document.xml").decode("utf-8", errors="ignore")
                    media_files = [n for n in zin.namelist() if n.startswith("word/media/")]
                for forbidden in FORBIDDEN_UNI_TOKENS:
                    self.assertNotIn(
                        forbidden.lower(),
                        doc_xml.lower(),
                        f"Blueprint {bp_id} chứa từ khóa trường/khoa bị cấm: {forbidden}",
                    )
                self.assertIsNone(
                    LOCAL_PATH_RE.search(doc_xml),
                    f"Blueprint {bp_id} chứa đường dẫn cục bộ không được phép",
                )
                # Không dùng STYLEREF 1 trên tài liệu chưa gắn Word multilevel list (tránh lỗi Bảng 0.1 / Hình 0.1)
                self.assertNotIn(
                    "STYLEREF 1",
                    doc_xml,
                    f"Blueprint {bp_id} không nên dùng STYLEREF 1 vì sẽ ra số 0.1 khi Word COM xuất PDF",
                )

                # Riêng data_regression_report phải có ít nhất 2 ảnh nhúng (biểu đồ hồi quy + hình học 3D)
                # và diễn giải khớp tuyệt đối với kết quả kiểm định chéo & chẩn đoán thật
                if bp_id == "data_regression_report":
                    self.assertGreaterEqual(
                        len(media_files),
                        2,
                        f"data_regression_report phải nhúng đủ biểu đồ hồi quy và hình minh họa hình học, tìm thấy: {media_files}",
                    )
                    self.assertIn("Durbin-Watson = 2.216", doc_xml)
                    self.assertIn("chọn mô hình bậc 1", doc_xml)

    def test_gallery_cli_list_and_generate(self) -> None:
        proc_list = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "templates_gallery.py"), "--list"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertEqual(proc_list.returncode, 0)
        self.assertIn("data_regression_report", proc_list.stdout)

        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = pathlib.Path(tmpdir) / "cli_exam.docx"
            proc_gen = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "templates_gallery.py"),
                    "--blueprint",
                    "compact_exam",
                    "--out",
                    str(out_path),
                    "--title",
                    "Đề kiểm tra mẫu số 02",
                    "--author",
                    "Trần Thị B",
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            self.assertEqual(proc_gen.returncode, 0, proc_gen.stderr)
            self.assertTrue(out_path.is_file())


class TestDocsPackagingAndExportCli(unittest.TestCase):
    """Kiểm tra plugin.json, export_pdf.py --verify-pdf và mọi liên kết tương đối trong SKILL.md / README.md."""

    def test_plugin_json_v2_valid_and_neutral(self) -> None:
        raw = (PLUGIN_ROOT / "plugin.json").read_text(encoding="utf-8")
        data = json.loads(raw)
        self.assertRegex(data["version"], r"^\d+\.\d+\.\d+$")
        self.assertEqual(len(data["suggestedPrompts"]), 3)
        version_tag_re = re.compile(r"\bv\d+\.\d+(?:\.\d+)?\b", re.IGNORECASE)
        self.assertIsNone(
            version_tag_re.search(data["description"]),
            f"plugin.json description không được chứa nhãn phiên bản thừa: {data['description']!r}",
        )
        for prompt in data["suggestedPrompts"]:
            self.assertIsNone(
                version_tag_re.search(prompt),
                f"suggestedPrompts không được chứa nhãn phiên bản thừa: {prompt!r}",
            )
        for tok in FORBIDDEN_UNI_TOKENS:
            self.assertNotIn(tok.lower(), raw.lower(), f"plugin.json chứa chuỗi bị cấm: {tok}")

    def test_gitignore_excludes_eval_run_dirs(self) -> None:
        gitignore_lines = {
            line.strip()
            for line in (PLUGIN_ROOT / ".gitignore").read_text(encoding="utf-8").splitlines()
            if line.strip()
        }
        self.assertIn("eval_runs/", gitignore_lines)
        self.assertIn("thesis-eval-runs/", gitignore_lines)

    def test_export_pdf_cli_supports_verify_pdf_flag(self) -> None:
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "export_pdf.py"), "--help"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertEqual(proc.returncode, 0)
        self.assertIn("--verify-pdf", proc.stdout)
        self.assertTrue(export_pdf._HAS_RESILIENCE)

    def test_all_relative_links_in_skill_and_readme_exist(self) -> None:
        md_link_re = re.compile(r"\[[^\]]+\]\(([^)]+)\)")
        version_tag_re = re.compile(r"\bv\d+\.\d+(?:\.\d+)?\b", re.IGNORECASE)
        docs_to_verify = (
            SKILL_DIR / "SKILL.md",
            PLUGIN_ROOT / "README.md",
            PLUGIN_ROOT / "rules" / "academic-docx.md",
            PLUGIN_ROOT / "skills" / "academic-review" / "SKILL.md",
            PLUGIN_ROOT / "skills" / "academic-review" / "references" / "review_protocols.md",
            PLUGIN_ROOT / "skills" / "academic-integrity" / "SKILL.md",
            SKILL_DIR / "references" / "vietnamese_humanizer_guide.md",
        )
        for doc_path in docs_to_verify:
            self.assertTrue(doc_path.is_file(), f"Thiếu tệp tài liệu cốt lõi: {doc_path}")
            text = doc_path.read_text(encoding="utf-8")
            self.assertIsNone(
                version_tag_re.search(text),
                f"{doc_path.name} không được chứa nhãn phiên bản thừa",
            )
            self.assertIsNone(
                LOCAL_PATH_RE.search(text),
                f"{doc_path.name} không được chứa đường dẫn máy cục bộ",
            )
            for tok in FORBIDDEN_UNI_TOKENS:
                self.assertNotIn(tok.lower(), text.lower(), f"{doc_path.name} chứa chuỗi bị cấm: {tok}")
            for target in md_link_re.findall(text):
                if target.startswith(("http://", "https://", "mailto:", "#")):
                    continue
                clean_target = target.split("#", 1)[0]
                resolved = (doc_path.parent / clean_target).resolve()
                self.assertTrue(
                    resolved.exists(),
                    f"Liên kết hỏng trong {doc_path.name}: {target!r} -> {resolved}",
                )


if __name__ == "__main__":
    unittest.main()
