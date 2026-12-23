"""
Bộ kiểm thử đơn vị cho module intake_confidence.py.

Bao phủ:
- Gộp điểm tin cậy Bayesian log-odds (cắt biên, tăng cường, phạt mâu thuẫn).
- Cổng chọn lọc 3 tầng InformationGate và quy tắc chặn cứng số liệu/trích dẫn chưa xác minh.
- Nhận diện thể loại (softmax top-3 trên 13 genre_id) với tiểu luận, hồi quy, mạng máy tính, NCKH IMRaD.
- Kiểm toán tổng điểm rubric (khớp checksum vs lệch checksum, đối chiếu chéo).
- Phát hiện trang PDF có hình vẽ vector/ảnh cần soi PNG (tin cậy text < 0.45).
- Trích thông số định dạng XML/văn bản và bắt mâu thuẫn chéo.
- Chọn lọc bằng chứng tinh gọn MMR (khử trùng lặp, tôn trọng ngân sách max_words, fallback BoW).
- Giao diện CLI và tính tuần tự hóa JSON của IntakeReport.
"""
from __future__ import annotations

import contextlib
import io
import json
import pathlib
import sys
import tempfile
import unittest
import warnings

import docx
from docx.shared import Cm, Pt
import fitz

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import intake_confidence as ic


def _create_sample_docx(
    path: pathlib.Path,
    paragraphs: list[str],
    table_rows: list[list[str]] | None = None,
    font_name: str = "Times New Roman",
    font_size_pt: float = 13.0,
    line_spacing: float = 1.3,
    margins_cm: tuple[float, float, float, float] = (2.5, 2.5, 3.0, 2.0),
) -> pathlib.Path:
    """Tạo tệp .docx kiểm thử có cấu hình XML khổ A4, lề, font và bảng tùy chọn."""
    document = docx.Document()
    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(margins_cm[0])
    section.bottom_margin = Cm(margins_cm[1])
    section.left_margin = Cm(margins_cm[2])
    section.right_margin = Cm(margins_cm[3])

    normal = document.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(font_size_pt)
    normal.paragraph_format.line_spacing = line_spacing

    for text in paragraphs:
        para = document.add_paragraph()
        para.paragraph_format.line_spacing = line_spacing
        run = para.add_run(text)
        run.font.name = font_name
        run.font.size = Pt(font_size_pt)

    if table_rows:
        table = document.add_table(rows=len(table_rows), cols=len(table_rows[0]))
        for r_idx, row_vals in enumerate(table_rows):
            for c_idx, cell_val in enumerate(row_vals):
                table.cell(r_idx, c_idx).text = cell_val

    document.save(str(path))
    return path


def _create_pdf_with_vector_diagram(path: pathlib.Path) -> pathlib.Path:
    """Tạo PDF 2 trang: trang 1 chỉ có chữ số rõ, trang 2 có sơ đồ hình học vector phức tạp."""
    pdf = fitz.open()
    try:
        # Trang 1: văn bản số thuần không hình vẽ
        p1 = pdf.new_page(width=595, height=842)
        p1.insert_text(
            (72, 72),
            "BAO CAO PHAN TICH DU LIEU VA HOI QUY TUYEN TINH\n"
            "Linear regression, OLS, R-squared, RMSE, ANOVA, VIF, residuals.\n"
            "Yeu cau trinh bay: kho giay A4, font Times New Roman 13pt, trich dan APA 7.\n"
            "Tong diem: 10 diem\n"
            "Cau 1 (4.0 diem): Xay dung mo hinh hoi quy tuyen tinh OLS.\n"
            "Cau 2 (6.0 diem): Kiem dinh gia thuyet, VIF va danh gia phan du.\n",
            fontsize=11,
        )

        # Trang 2: hình vẽ hình học vector (hình tròn, tam giác cạnh chéo, mũi tên, nhãn mạch)
        p2 = pdf.new_page(width=595, height=842)
        p2.insert_text((72, 72), "Hinh 1: So do hinh hoc va mach dien Kirchhoff (+12V, R1, R2)", fontsize=11)
        shape = p2.new_shape()
        shape.draw_circle((220, 260), 65)
        shape.draw_line((120, 380), (320, 180))
        shape.draw_line((320, 180), (420, 380))
        shape.draw_line((120, 380), (420, 380))
        shape.draw_rect(fitz.Rect(240, 230, 300, 290))
        shape.finish(color=(0, 0, 0), width=1.5)
        shape.commit()
        p2.insert_text((195, 265), "(+) 12V (-)", fontsize=10)

        pdf.save(str(path))
    finally:
        pdf.close()
    return path


def _create_pdf_with_embedded_image(path: pathlib.Path) -> pathlib.Path:
    """Tạo PDF có ảnh raster nhúng để kiểm tra phát hiện page.get_images()."""
    pdf = fitz.open()
    try:
        page = pdf.new_page(width=595, height=842)
        page.insert_text((72, 72), "Trang de thi mang may tinh co so do topology dinh kem.", fontsize=11)
        # Sinh ảnh PNG đơn giản 64x64 trong bộ nhớ bằng fitz.Pixmap
        pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 64, 64), 0)
        pix.set_rect(pix.irect, (40, 120, 200))
        png_bytes = pix.tobytes("png")
        page.insert_image(fitz.Rect(72, 120, 260, 260), stream=png_bytes)
        pdf.save(str(path))
    finally:
        pdf.close()
    return path


class TestBayesianPoolingAndGate(unittest.TestCase):
    """Kiểm thử mô hình Bayesian log-odds và cổng chọn lọc 3 tầng."""

    def test_combine_evidence_scores_properties(self) -> None:
        # Tín hiệu đơn trọng số 1 phải hoàn trả đúng xác suất gốc
        self.assertAlmostEqual(ic.combine_evidence_scores([(0.85, 1.0)]), 0.85, places=5)
        self.assertEqual(ic.combine_evidence_scores([]), 0.5)

        # Nhiều tín hiệu đồng thuận làm tăng điểm tin cậy
        base = ic.combine_evidence_scores([(0.80, 1.0)])
        boosted = ic.combine_evidence_scores([(0.80, 1.0), (0.85, 0.8)])
        self.assertGreater(boosted, base)

        # Tín hiệu mâu thuẫn (p < 0.5) làm giảm mạnh điểm tin cậy
        penalized = ic.combine_evidence_scores([(0.90, 0.8), (0.12, 1.4)])
        self.assertLess(penalized, 0.50)

        # Cắt biên an toàn không sinh inf / NaN ở cực trị 0.0 và 1.0
        high_extreme = ic.combine_evidence_scores([(1.0, 10.0), (1.0, 10.0)])
        low_extreme = ic.combine_evidence_scores([(0.0, 10.0), (0.0, 10.0)])
        self.assertGreater(high_extreme, 0.9999)
        self.assertLessEqual(high_extreme, 1.0)
        self.assertLess(low_extreme, 0.0001)
        self.assertGreaterEqual(low_extreme, 0.0)

    def test_information_gate_three_tiers_and_hard_unverified_block(self) -> None:
        gate = ic.InformationGate(auto_threshold=0.85, confirm_threshold=0.55)

        self.assertEqual(gate.classify(0.92), ic.TIER_AUTO_ACCEPT)
        self.assertEqual(gate.classify(0.70), ic.TIER_NEEDS_CONFIRMATION)
        self.assertEqual(gate.classify(0.40), ic.TIER_REJECT_OR_HOLD)

        # Chặn cứng: unverified_external=True không bao giờ được AUTO_ACCEPT
        self.assertEqual(gate.classify(0.99, unverified_external=True), ic.TIER_NEEDS_CONFIRMATION)
        self.assertEqual(gate.classify(0.30, unverified_external=True), ic.TIER_REJECT_OR_HOLD)

        with self.assertRaises(ValueError):
            ic.InformationGate(auto_threshold=0.50, confirm_threshold=0.80)

        claims = [
            {
                "claim_id": "c_verified_num",
                "text": "Mô hình đạt R^2 = 0.89 và RMSE = 1.42 trên tập kiểm thử.",
                "confidence": 0.93,
                "verified_source": True,
                "source": "results.docx",
            },
            {
                "claim_id": "c_unverified_num",
                "text": "Tỷ lệ tăng trưởng đạt 42.5% trong năm 2025.",
                "confidence": 0.96,
                "verified_source": False,
            },
            {
                "claim_id": "c_unverified_citation",
                "text": "Theo nghiên cứu trước (Nguyen, 2023), độ chính xác tăng 18% [citation needed].",
                "confidence": 0.95,
                "has_citation": True,
                "unverified_external": True,
            },
            {
                "claim_id": "c_low_conf",
                "text": "Nhãn mờ đọc từ sơ đồ cho thấy điện áp 15V.",
                "confidence": 0.32,
                "verified_source": False,
            },
            {
                "claim_id": "c_mid_conf",
                "text": "Đề xuất chia báo cáo thành 4 mục chính.",
                "confidence": 0.72,
                "verified_source": True,
                "source": "prompt.txt",
            },
        ]

        gated = gate.filter_claims(claims)
        accepted_ids = {c["claim_id"] for c in gated["accepted"]}
        confirm_ids = {c["claim_id"] for c in gated["needs_confirmation"]}
        rejected_ids = {c["claim_id"] for c in gated["rejected"]}

        self.assertEqual(accepted_ids, {"c_verified_num"})
        self.assertIn("c_unverified_num", confirm_ids)
        self.assertIn("c_unverified_citation", confirm_ids)
        self.assertIn("c_mid_conf", confirm_ids)
        self.assertEqual(rejected_ids, {"c_low_conf"})
        self.assertEqual(gated["summary"]["blocked_unverified_count"], 2)


class TestGenreDetectionAndRules(unittest.TestCase):
    """Kiểm thử nhận diện thể loại (softmax top-3) cho nhiều thể loại học thuật."""

    def test_detect_multiple_academic_genres(self) -> None:
        samples = {
            "essay_political_social": (
                "TIỂU LUẬN KINH TẾ CHÍNH TRỊ MÁC - LÊNIN\n"
                "Đề tài: Quy luật giá trị thặng dư trong nền kinh tế thị trường định hướng xã hội chủ nghĩa.\n"
                "Yêu cầu: Trình bày cơ sở lý luận chính trị, phân tích quy luật và liên hệ thực tiễn sinh viên.\n"
                "Trích dẫn chuẩn APA 7, độ dài từ 10 đến 15 trang."
            ),
            "data_regression_report": (
                "BÁO CÁO PHÂN TÍCH DỮ LIỆU VÀ HỒI QUY TUYẾN TÍNH ĐA BIẾN\n"
                "Xây dựng mô hình Ordinary Least Squares (OLS), báo cáo R-squared, Adjusted R-squared, "
                "RMSE, bảng ANOVA, kiểm định p-value, kiểm tra đa cộng tuyến VIF, phương sai thay đổi "
                "và phân tích phần dư (residuals) kèm khoảng tin cậy 95%."
            ),
            "network_exam": (
                "BÀI THI THỰC HÀNH MẠNG MÁY TÍNH\n"
                "Yêu cầu chia mạng con bằng kỹ thuật VLSM và FLSM, lập bảng địa chỉ IP, Subnet Mask, "
                "Default Gateway, cấu hình định tuyến động OSPF, RIPv2, VLAN và ACL trên Cisco Packet Tracer."
            ),
            "research_imrad": (
                "BÁO CÁO ĐỀ TÀI NGHIÊN CỨU KHOA HỌC SINH VIÊN (CHUẨN IMRaD)\n"
                "Cấu trúc bắt buộc: Abstract (Tóm tắt nghiên cứu), Mở đầu, Tổng quan nghiên cứu, "
                "Phương pháp thực nghiệm (Experimental setup), Kết quả và thảo luận (Results and Discussion), "
                "so sánh baseline và ablation study kiểm chứng giả thuyết nghiên cứu."
            ),
        }

        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            for expected_genre, content in samples.items():
                fp = base / f"{expected_genre}.txt"
                fp.write_text(content, encoding="utf-8")
                report = ic.analyze_intake([str(fp)])

                dg = report["detected_genre"]
                self.assertEqual(
                    dg["value"],
                    expected_genre,
                    f"Nhận diện sai thể loại: mong đợi {expected_genre}, nhận được {dg}",
                )
                self.assertEqual(dg["tier"], ic.TIER_AUTO_ACCEPT)
                self.assertEqual(len(dg["top_candidates"]), 3)
                # Kiểm tra tính chất xác suất hậu nghiệm softmax top-3
                probs = [c["probability"] for c in dg["top_candidates"]]
                self.assertEqual(probs, sorted(probs, reverse=True))
                self.assertLessEqual(sum(probs), 1.0001)
                self.assertEqual(dg["top_candidates"][0]["genre_id"], expected_genre)
                for cand in dg["top_candidates"]:
                    self.assertIn(cand["genre_id"], ic.CANONICAL_GENRES)

    def test_custom_mandatory_rules_toml_loading(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            toml_path = base / "mandatory_rules.toml"
            toml_path.write_text(
                '[genres.case_study_econ_biz]\n'
                'display_name = "Case Study Custom"\n'
                'recommended_profile = "A"\n'
                'keywords = ["ma tran ansoff", "phan tich chuoi gia tri porter", "tinh huong nganh ban le"]\n',
                encoding="utf-8",
            )
            doc_path = base / "case.txt"
            doc_path.write_text(
                "Đề bài áp dụng ma tran ansoff và phan tich chuoi gia tri porter cho tinh huong nganh ban le.",
                encoding="utf-8",
            )
            report = ic.build_intake_report([str(doc_path)], rules_path=str(toml_path)).to_dict()
            self.assertEqual(report["detected_genre"]["value"], "case_study_econ_biz")
            self.assertTrue(
                any("mandatory_rules.toml" in r for r in report["detected_genre"]["reasons"])
            )


class TestRubricAuditAndFormatting(unittest.TestCase):
    """Kiểm thử đối chiếu tổng điểm rubric khớp vs lệch và trích xuất thông số định dạng."""

    def test_rubric_checksum_match_vs_mismatch(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)

            # Trường hợp 1: Bảng .docx có tổng khớp 10.0 == 10.0 + đối chiếu chéo với đề
            rubric_match_docx = _create_sample_docx(
                base / "rubric_match.docx",
                paragraphs=["Bảng tiêu chí chấm điểm báo cáo đồ án phần mềm (Times New Roman 13pt, APA 7)."],
                table_rows=[
                    ["Tiêu chí", "Mô tả", "Điểm"],
                    ["Đặc tả yêu cầu SRS", "Đủ Use Case và ERD", "2.5"],
                    ["Kiến trúc và cài đặt", "Mã nguồn sạch, chạy đúng", "4.0"],
                    ["Kiểm thử hệ thống", "Có bảng Test Case đầy đủ", "2.5"],
                    ["Trình bày và trích dẫn", "Đúng mẫu báo cáo và APA 7", "1.0"],
                    ["Tổng cộng", "", "10.0"],
                ],
            )
            prompt_match_txt = base / "prompt_match.txt"
            prompt_match_txt.write_text(
                "ĐỒ ÁN PHẦN MỀM - HỆ THỐNG QUẢN LÝ THƯ VIỆN\n"
                "Quy định: khổ giấy A4, font Times New Roman, cỡ chữ 13pt, giãn dòng 1.3, "
                "lề trên 2.5cm, lề dưới 2.5cm, lề trái 3cm, lề phải 2cm, trích dẫn APA 7.\n"
                "Đặt tên file nộp: SV000001_SV000002.pdf. Độ dài từ 15 đến 25 trang.\n"
                "Thang điểm: 10 điểm\n"
                "Phần 1 - Đặc tả yêu cầu SRS: 2.5 điểm\n"
                "Phần 2 - Kiến trúc và cài đặt: 4.0 điểm\n"
                "Phần 3 - Kiểm thử hệ thống: 2.5 điểm\n"
                "Phần 4 - Trình bày và trích dẫn: 1.0 điểm\n",
                encoding="utf-8",
            )

            report_match = ic.analyze_intake(
                [str(prompt_match_txt)],
                rubric_path=str(rubric_match_docx),
            )
            ra_match = report_match["rubric_audit"]
            self.assertEqual(ra_match["status"], "MATCH")
            self.assertTrue(ra_match["checksum_match"])
            self.assertEqual(ra_match["computed_total"], 10.0)
            self.assertEqual(ra_match["declared_total"], 10.0)
            self.assertEqual(ra_match["delta"], 0.0)
            self.assertEqual(ra_match["tier"], ic.TIER_AUTO_ACCEPT)
            self.assertGreaterEqual(ra_match["confidence"], 0.90)
            self.assertTrue(all(it["cross_verified"] for it in ra_match["items"]))

            # Kiểm tra trích xuất đầy đủ các thông số định dạng và không bị nhầm 13pt thành điểm rubric
            specs = report_match["formatting_specs"]
            self.assertEqual(specs["paper_size"]["value"], "A4")
            self.assertEqual(specs["font_family"]["value"], "Times New Roman")
            self.assertEqual(specs["font_size_pt"]["value"], 13.0)
            self.assertEqual(specs["line_spacing"]["value"], 1.3)
            self.assertEqual(specs["citation_style"]["value"], "apa7")
            self.assertEqual(specs["page_limit"]["value"], {"min_pages": 15, "max_pages": 25})
            self.assertEqual(specs["filename_rule"]["value"], "SV000001_SV000002.pdf")
            self.assertEqual(specs["margins"]["value"]["left_cm"], 3.0)

            # Trường hợp 2: Lệch tổng điểm rubric (2.0 + 3.5 + 3.0 = 8.5 != 10.0)
            prompt_mismatch = base / "prompt_mismatch.txt"
            prompt_mismatch.write_text(
                "BÀI TẬP ĐẠI SỐ TUYẾN TÍNH (Tổng điểm: 10 điểm)\n"
                "Bài 1 (2.0 điểm): Khử Gauss giải hệ phương trình tuyến tính.\n"
                "Bài 2 (3.5 điểm): Trực chuẩn hóa Gram-Schmidt.\n"
                "Bài 3 (3.0 điểm): Chéo hóa ma trận và tìm trị riêng.\n",
                encoding="utf-8",
            )
            report_mismatch = ic.analyze_intake([str(prompt_mismatch)])
            ra_mis = report_mismatch["rubric_audit"]
            self.assertEqual(ra_mis["status"], "MISMATCH")
            self.assertFalse(ra_mis["checksum_match"])
            self.assertEqual(ra_mis["computed_total"], 8.5)
            self.assertEqual(ra_mis["declared_total"], 10.0)
            self.assertEqual(ra_mis["delta"], -1.5)
            self.assertEqual(ra_mis["tier"], ic.TIER_NEEDS_CONFIRMATION)
            self.assertLess(ra_mis["confidence"], ra_match["confidence"])
            self.assertTrue(
                any(q["field"] == "rubric_audit" for q in report_mismatch["confirmation_questions"])
            )

    def test_formatting_conflict_triggers_needs_confirmation(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            tpl_docx = _create_sample_docx(
                base / "template.docx",
                paragraphs=["Mẫu báo cáo sử dụng Calibri 11pt."],
                font_name="Calibri",
                font_size_pt=11.0,
            )
            prompt_txt = base / "prompt.txt"
            prompt_txt.write_text(
                "Yêu cầu bài tiểu luận Triết học Mác - Lênin: font chữ Times New Roman, cỡ chữ 13pt.",
                encoding="utf-8",
            )
            report = ic.analyze_intake([str(prompt_txt), str(tpl_docx)])
            self.assertEqual(report["formatting_specs"]["font_family"]["tier"], ic.TIER_NEEDS_CONFIRMATION)
            self.assertEqual(report["formatting_specs"]["font_size_pt"]["tier"], ic.TIER_NEEDS_CONFIRMATION)
            q_fields = {q["field"] for q in report["confirmation_questions"]}
            self.assertIn("formatting_specs.font_family", q_fields)
            self.assertIn("formatting_specs.font_size_pt", q_fields)

    def test_rubric_tong_quan_tai_lieu_not_mistaken_for_total_and_unverified_claim_blocked(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            docx_path = _create_sample_docx(
                base / "imrad_rubric.docx",
                paragraphs=[
                    "Báo cáo nghiên cứu khoa học chuẩn IMRaD (Abstract, Methodology, Results and Discussion).",
                    "Tỷ lệ cải thiện hiệu năng đạt 37.5% theo ước tính sơ bộ [citation needed].",
                ],
                table_rows=[
                    ["Tiêu chí đánh giá", "Điểm"],
                    ["Tổng quan tài liệu", "2.5"],
                    ["Phương pháp thực nghiệm", "3.5"],
                    ["Kết quả và thảo luận", "4.0"],
                    ["Tổng cộng", "10.0"],
                ],
            )
            report = ic.analyze_intake([str(docx_path)])
            ra = report["rubric_audit"]
            self.assertEqual(ra["status"], "MATCH")
            self.assertEqual(len(ra["items"]), 3)
            self.assertEqual(ra["items"][0]["label"], "Tổng quan tài liệu")
            self.assertEqual(ra["computed_total"], 10.0)
            self.assertEqual(ra["declared_total"], 10.0)

            # Câu có [citation needed] và số liệu 37.5% không được lọt vào accepted
            accepted_texts = [c["text"] for c in report["gated_claims"]["accepted"]]
            self.assertFalse(any("37.5%" in t for t in accepted_texts))


class TestDiagramDetectionAndMMR(unittest.TestCase):
    """Kiểm thử phát hiện trang PDF hình vẽ vector/ảnh và thuật toán lọc bằng chứng MMR."""

    def test_pdf_vector_diagram_page_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = _create_pdf_with_vector_diagram(pathlib.Path(tmpdir) / "exam_diagram.pdf")
            report = ic.analyze_intake([str(pdf_path)], query="hồi quy tuyến tính OLS VIF", budget_words=200)

            diagrams = report["diagram_pages_requiring_vision"]
            self.assertEqual(len(diagrams), 1)
            d = diagrams[0]
            self.assertEqual(d["page"], 2)
            self.assertTrue(d["requires_vision_png"])
            self.assertLess(d["text_confidence"], 0.45)
            self.assertEqual(d["tier"], ic.TIER_REJECT_OR_HOLD)
            self.assertGreaterEqual(d["curve_count"], 1)
            self.assertGreaterEqual(d["diagonal_line_count"], 2)

            # Các đoạn trích từ trang 2 có sơ đồ (< 0.45) không được lọt vào selected_evidence
            selected_pages = {c["page"] for c in report["selected_evidence"]}
            self.assertNotIn(2, selected_pages)
            self.assertIn(1, selected_pages)

    def test_pdf_embedded_image_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = _create_pdf_with_embedded_image(pathlib.Path(tmpdir) / "net_img.pdf")
            report = ic.analyze_intake([str(pdf_path)])
            diagrams = report["diagram_pages_requiring_vision"]
            self.assertEqual(len(diagrams), 1)
            self.assertEqual(diagrams[0]["page"], 1)
            self.assertGreaterEqual(diagrams[0]["image_count"], 1)
            self.assertLess(diagrams[0]["text_confidence"], 0.45)

    def test_mmr_deduplication_confidence_floor_and_word_budget(self) -> None:
        chunks = [
            ic.EvidenceChunk(
                chunk_id="c1",
                text="Mô hình hồi quy tuyến tính OLS ước lượng tham số bằng cực tiểu hóa tổng bình phương phần dư.",
                source="doc.pdf",
                page=1,
                has_numbers=False,
                has_citation=False,
                extraction_reliability=0.90,
                confidence=0.92,
            ),
            ic.EvidenceChunk(
                chunk_id="c1_dup",
                text="Mô hình hồi quy tuyến tính OLS ước lượng tham số bằng cực tiểu hóa tổng bình phương phần dư.",
                source="doc.pdf",
                page=2,
                has_numbers=False,
                has_citation=False,
                extraction_reliability=0.90,
                confidence=0.91,
            ),
            ic.EvidenceChunk(
                chunk_id="c2_diverse",
                text="Kiểm định đa cộng tuyến VIF và biểu đồ phần dư kiểm tra giả định phương sai đồng nhất của OLS.",
                source="doc.pdf",
                page=3,
                has_numbers=False,
                has_citation=False,
                extraction_reliability=0.90,
                confidence=0.89,
            ),
            ic.EvidenceChunk(
                chunk_id="c3_low_conf",
                text="Hồi quy tuyến tính OLS đọc từ trang hình vẽ nhiễu cần kiểm tra PNG.",
                source="doc.pdf",
                page=4,
                has_numbers=False,
                has_citation=False,
                extraction_reliability=0.25,
                confidence=0.30,
            ),
            ic.EvidenceChunk(
                chunk_id="c4_extra",
                text="Báo cáo kết quả hồi quy cần kèm khoảng tin cậy 95% và chỉ số RMSE đánh giá sai số dự báo.",
                source="doc.pdf",
                page=5,
                has_numbers=True,
                has_citation=False,
                extraction_reliability=0.90,
                confidence=0.88,
            ),
        ]

        # Ngân sách 45 từ: đủ cho ~2 đoạn đa dạng, phải loại bản trùng c1_dup và bản tin cậy thấp c3_low_conf
        selected = ic.select_salient_evidence(
            chunks=chunks,
            query="hồi quy tuyến tính OLS VIF phần dư RMSE",
            max_words=45,
            min_confidence=0.55,
            lambda_mmr=0.7,
        )
        selected_ids = [c.chunk_id for c in selected]
        total_words = sum(len(c.text.split()) for c in selected)

        self.assertLessEqual(total_words, 45)
        self.assertNotIn("c3_low_conf", selected_ids)
        self.assertFalse("c1" in selected_ids and "c1_dup" in selected_ids)
        self.assertGreaterEqual(len(selected), 2)
        self.assertTrue(all(c.relevance_score >= 0.0 for c in selected))

        # Kiểm thử fallback Bag-of-Words cosine khi corpus cực ngắn (1 chunk)
        short_selected = ic.select_salient_evidence(
            chunks=[chunks[0]],
            query="hồi quy OLS",
            max_words=50,
            min_confidence=0.55,
        )
        self.assertEqual(len(short_selected), 1)
        self.assertGreater(short_selected[0].relevance_score, 0.0)


class TestCLIAndSerialization(unittest.TestCase):
    """Kiểm thử CLI intake_confidence.py và định dạng JSON đầu ra."""

    def test_cli_json_out_and_confirmation_filter(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            md_path = base / "assignment.md"
            md_path.write_text(
                "# BÁO CÁO PHÂN TÍCH HỒI QUY TUYẾN TÍNH\n\n"
                "Sử dụng OLS, R-squared, RMSE, ANOVA, VIF để đánh giá mô hình.\n"
                "Định dạng: khổ giấy A4, font Times New Roman, cỡ chữ 13pt, trích dẫn APA 7.\n\n"
                "| Tiêu chí | Điểm |\n"
                "| --- | --- |\n"
                "| Làm sạch dữ liệu | 2.0 |\n"
                "| Mô hình hồi quy OLS | 5.0 |\n"
                "| Kiểm định và thảo luận | 3.0 |\n"
                "| Tổng cộng | 10.0 |\n",
                encoding="utf-8",
            )
            out_json = base / "out" / "report.json"

            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                rc = ic.main(
                    [
                        str(md_path),
                        "--query",
                        "mô hình hồi quy OLS và tiêu chí chấm điểm",
                        "--budget-words",
                        "120",
                        "--json-out",
                        str(out_json),
                    ]
                )

            self.assertEqual(rc, 0)
            self.assertTrue(out_json.is_file())
            payload = json.loads(out_json.read_text(encoding="utf-8"))

            for key in (
                "inputs",
                "detected_language",
                "detected_genre",
                "formatting_specs",
                "rubric_audit",
                "diagram_pages_requiring_vision",
                "gated_claims",
                "selected_evidence",
                "confirmation_questions",
            ):
                self.assertIn(key, payload)

            self.assertEqual(payload["detected_language"]["value"], "vi")
            self.assertEqual(payload["detected_genre"]["value"], "data_regression_report")
            self.assertEqual(payload["rubric_audit"]["status"], "MATCH")
            # Mục đã AUTO_ACCEPT không xuất hiện trong confirmation_questions
            q_fields = {q["field"] for q in payload["confirmation_questions"]}
            self.assertNotIn("detected_genre", q_fields)
            self.assertNotIn("rubric_audit", q_fields)


class TestHardeningRealDocuments(unittest.TestCase):
    """Kiểm thử gia cố: bảng lồng/ô gộp .docx, nhận diện lab C, mốc điểm đề thi và 0 UserWarning."""

    def test_docx_nested_tables_merged_cells_and_c_lab_recognition(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            lab_path = pathlib.Path(tmpdir) / "weekly_c_lab.docx"
            document = docx.Document()
            tbl = document.add_table(rows=4, cols=2)

            # Gộp ngang dòng tiêu đề để kiểm tra khử trùng lặp ô gộp ngang theo _tc
            hdr_cell = tbl.cell(0, 0).merge(tbl.cell(0, 1))
            hdr_cell.text = "PHIẾU NỘP BÀI THỰC HÀNH - TUẦN 4 (LAB 4)"

            tbl.cell(1, 0).text = "Bài 1 (4.0 điểm)"
            code_cell = tbl.cell(1, 1)
            code_cell.text = "#include <stdio.h>"
            code_cell.add_paragraph("typedef struct { int id; float gpa; } Student;")
            code_cell.add_paragraph('void print_item(Student s) { printf("%d %.2f\\n", s.id, s.gpa); }')
            code_cell.add_paragraph('int main() { Student s; scanf("%d %f", &s.id, &s.gpa); print_item(s); return 0; }')

            # Gộp dọc cột 0 ở dòng 2-3 để kiểm tra khử trùng lặp ô gộp dọc theo _tc
            merged_v = tbl.cell(2, 0).merge(tbl.cell(3, 0))
            merged_v.text = "Bài 2 (6,0 điểm)"

            # Bảng lồng nhau bên trong ô bảng ngoài (Test Case)
            host_cell = tbl.cell(2, 1)
            host_cell.text = "Bảng kiểm thử Test Case:"
            nested = host_cell.add_table(rows=2, cols=3)
            nested.cell(0, 0).text = "Test Case"
            nested.cell(0, 1).text = "Input"
            nested.cell(0, 2).text = "Expected Output"
            nested.cell(1, 0).text = "TC_NESTED_01"
            nested.cell(1, 1).text = "101 8.5"
            nested.cell(1, 2).text = "101 8.50"
            tbl.cell(3, 1).text = "Nhận xét ngắn gọn sau khi chạy chương trình."

            document.save(str(lab_path))

            parsed = ic._read_docx(lab_path, role="input")
            self.assertEqual(parsed.text.count("PHIẾU NỘP BÀI THỰC HÀNH"), 1)
            self.assertEqual(parsed.text.count("Bài 2 (6,0 điểm)"), 1)
            self.assertIn("TC_NESTED_01", parsed.text)
            self.assertIn("#include <stdio.h>", parsed.text)

            report = ic.analyze_intake([str(lab_path)])
            dg = report["detected_genre"]
            self.assertEqual(dg["value"], "lab_report")
            self.assertGreaterEqual(dg["confidence"], 0.85)
            self.assertEqual(dg["tier"], ic.TIER_AUTO_ACCEPT)

            ra = report["rubric_audit"]
            self.assertEqual(ra["computed_sum"], 10.0)
            self.assertEqual(ra["computed_total"], 10.0)
            self.assertEqual(ra["status"], "STANDARD_SCALE_MATCH")
            self.assertEqual(len(ra["items"]), 2)

    def test_exam_score_heading_patterns_and_standard_scale_totals(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)

            # 1. Mẫu tiếng Việt không ghi dòng Tổng điểm, tổng đúng 10.0
            vi_exam = base / "vi_exam_10.txt"
            vi_exam.write_text(
                "BÀI LÀM KIỂM TRA GIỮA KỲ\n"
                "Câu 1 (3 điểm): Phân tích kiến trúc hệ điều hành.\n"
                "Câu 2 (7,0 điểm): Trình bày cơ chế lập lịch tiến trình.\n",
                encoding="utf-8",
            )
            rep_vi = ic.analyze_intake([str(vi_exam)])
            ra_vi = rep_vi["rubric_audit"]
            self.assertEqual([(it["label"], it["points"]) for it in ra_vi["items"]], [("Câu 1", 3.0), ("Câu 2", 7.0)])
            self.assertEqual(ra_vi["computed_sum"], 10.0)
            self.assertEqual(ra_vi["computed_total"], 10.0)
            self.assertIsNone(ra_vi["declared_total"])
            self.assertEqual(ra_vi["inferred_standard_total"], 10.0)
            self.assertEqual(ra_vi["status"], "STANDARD_SCALE_MATCH")
            self.assertGreaterEqual(ra_vi["confidence"], 0.85)
            self.assertEqual(ra_vi["tier"], ic.TIER_AUTO_ACCEPT)
            self.assertEqual(rep_vi["detected_genre"]["value"], "exam_answer_sheet")

            # 2. Mẫu viết tắt đ và ngoặc vuông: "Bài 3 (1.25 đ)", "Câu 1 [2.5đ]"
            mixed_vi = base / "mixed_vi_10.txt"
            mixed_vi.write_text(
                "PHIẾU TRẢ LỜI BÀI THI TỰ LUẬN\n"
                "Câu 1 [2.5đ]: Giải hệ phương trình.\n"
                "Câu 2 (6.25 điểm): Chứng minh định lý.\n"
                "Bài 3 (1.25 đ): Tính định thức ma trận.\n",
                encoding="utf-8",
            )
            ra_mix = ic.analyze_intake([str(mixed_vi)])["rubric_audit"]
            self.assertEqual([it["points"] for it in ra_mix["items"]], [2.5, 6.25, 1.25])
            self.assertEqual(ra_mix["computed_sum"], 10.0)
            self.assertEqual(ra_mix["status"], "STANDARD_SCALE_MATCH")

            # 3. Mẫu tiếng Anh thang 10 và thang 100: "Question 1 (4 points)", "Problem 2 [6 pts]"
            en_10 = base / "en_exam_10.txt"
            en_10.write_text(
                "WRITTEN EXAM ANSWER SHEET\n"
                "Question 1 (4 points): Explain normalization forms.\n"
                "Problem 2 [6 pts]: Write SQL queries for joins.\n",
                encoding="utf-8",
            )
            ra_en10 = ic.analyze_intake([str(en_10)])["rubric_audit"]
            self.assertEqual([it["points"] for it in ra_en10["items"]], [4.0, 6.0])
            self.assertEqual(ra_en10["computed_sum"], 10.0)
            self.assertEqual(ra_en10["status"], "STANDARD_SCALE_MATCH")
            self.assertGreaterEqual(ra_en10["confidence"], 0.85)

            en_100 = base / "en_exam_100.txt"
            en_100.write_text(
                "WRITTEN EXAM ANSWER SHEET\n"
                "Question 1 (40 points): System architecture.\n"
                "Problem 2 [60 pts]: Concurrency control.\n",
                encoding="utf-8",
            )
            ra_en100 = ic.analyze_intake([str(en_100)])["rubric_audit"]
            self.assertEqual(ra_en100["computed_sum"], 100.0)
            self.assertEqual(ra_en100["inferred_standard_total"], 100.0)
            self.assertEqual(ra_en100["status"], "STANDARD_SCALE_MATCH")

            # 4. Tổng lẻ (7.0) không có dòng tổng điểm -> giữ NEEDS_CONFIRMATION
            odd_sum = base / "odd_sum.txt"
            odd_sum.write_text(
                "Câu 1 (3 điểm): Phần A.\n"
                "Câu 2 (4 điểm): Phần B.\n",
                encoding="utf-8",
            )
            ra_odd = ic.analyze_intake([str(odd_sum)])["rubric_audit"]
            self.assertEqual(ra_odd["computed_sum"], 7.0)
            self.assertEqual(ra_odd["status"], "NO_DECLARED_TOTAL")
            self.assertEqual(ra_odd["tier"], ic.TIER_NEEDS_CONFIRMATION)

    def test_docx_zero_userwarning_when_normal_style_is_localized(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            doc_path = pathlib.Path(tmpdir) / "localized_style.docx"
            document = docx.Document()
            # Giả lập tệp Word bản địa hóa: style_id="Normal" nhưng name khác "Normal"
            # (gọi trực tiếp doc.styles["Normal"] sẽ phát UserWarning của python-docx)
            for st in document.styles:
                if getattr(st, "style_id", None) == "Normal":
                    st.name = "Standard"
                    st.font.name = "Times New Roman"
                    st.font.size = Pt(13)
                    break

            document.add_paragraph("BÀI LÀM KIỂM TRA CUỐI KỲ")
            document.add_paragraph("Câu 1 (3 điểm): Trình bày nguyên lý hoạt động.")
            document.add_paragraph("Câu 2 (7,0 điểm): Phân tích ví dụ minh họa.")
            document.save(str(doc_path))

            with warnings.catch_warnings(record=True) as caught:
                warnings.simplefilter("always")
                report = ic.analyze_intake([str(doc_path)])

            user_warnings = [w for w in caught if issubclass(w.category, UserWarning)]
            self.assertEqual(
                user_warnings,
                [],
                f"Phát sinh UserWarning không mong muốn: {[str(w.message) for w in user_warnings]}",
            )
            self.assertEqual(report["formatting_specs"]["font_family"]["value"], "Times New Roman")
            self.assertEqual(report["formatting_specs"]["font_size_pt"]["value"], 13.0)
            self.assertEqual(report["rubric_audit"]["computed_sum"], 10.0)

    def test_pdf_repeated_small_header_logo_and_rounded_box_not_flagged(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = pathlib.Path(tmpdir) / "header_logo_and_diagrams.pdf"
            pdf = fitz.open()
            try:
                # Tạo ảnh PNG tổng hợp làm logo nhỏ (góc header) và ảnh sơ đồ nội dung lớn
                pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 80, 50), 0)
                pix.set_rect(pix.irect, (60, 100, 160))
                png_bytes = pix.tobytes("png")

                # Trang 1: trang bìa ít chữ có biểu trưng nhỏ (~1.4%) và hộp tiêu đề bo góc
                p1 = pdf.new_page(width=595, height=842)
                p1.insert_text((180, 200), "FINAL REPORT\nLINEAR ALGEBRA FOR IT\nAcademic Year 2026", fontsize=13)
                p1.insert_image(fitz.Rect(240, 260, 340, 320), stream=png_bytes)  # ~1.2% diện tích trang
                sh1 = p1.new_shape()
                # Khung bo góc 4 cạnh thẳng + 4 cung bo nhỏ
                sh1.draw_line((80, 420), (500, 420))
                sh1.draw_bezier((500, 420), (506, 420), (510, 424), (510, 430))
                sh1.draw_line((510, 430), (510, 470))
                sh1.draw_bezier((510, 470), (510, 476), (506, 480), (500, 480))
                sh1.draw_line((500, 480), (80, 480))
                sh1.draw_bezier((80, 480), (74, 480), (70, 476), (70, 470))
                sh1.draw_line((70, 470), (70, 430))
                sh1.draw_bezier((70, 430), (70, 424), (74, 420), (80, 420))
                sh1.finish(color=(0, 0, 0), width=1.0)
                sh1.commit()

                # Các trang 2..5 đều có logo lặp góc header (0.6% diện tích) + đường kẻ đầu/chân trang
                for pno in range(2, 6):
                    pg = pdf.new_page(width=595, height=842)
                    pg.insert_image(fitz.Rect(45, 45, 105, 78), stream=png_bytes)
                    hdr = pg.new_shape()
                    hdr.draw_line((45, 85), (550, 85))
                    hdr.draw_line((45, 780), (550, 780))
                    hdr.finish(color=(0, 0, 0), width=0.8)
                    hdr.commit()

                    if pno == 2:
                        pg.insert_text(
                            (50, 130),
                            "Linear algebra assignment covering Gaussian elimination, determinant, eigenvalues, "
                            "eigenvectors, Gram-Schmidt orthonormal basis, and transition matrix verification.\n"
                            "Students must show every elementary row operation and cite background theorems clearly.",
                            fontsize=11,
                        )
                        # Thêm hộp bo góc tcolorbox trong thân trang 2 (không được gắn cờ là hình vẽ)
                        box = pg.new_shape()
                        box.draw_line((50, 240), (530, 240))
                        box.draw_bezier((530, 240), (536, 240), (540, 244), (540, 250))
                        box.draw_line((540, 250), (540, 440))
                        box.draw_bezier((540, 440), (540, 446), (536, 450), (530, 450))
                        box.draw_line((530, 450), (50, 450))
                        box.draw_bezier((50, 450), (44, 450), (40, 446), (40, 440))
                        box.draw_line((40, 440), (40, 250))
                        box.draw_bezier((40, 250), (40, 244), (44, 240), (50, 240))
                        box.finish(color=(0, 0, 0), width=1.0)
                        box.commit()
                    elif pno == 3:
                        pg.insert_text((50, 130), "Exercise 3. Traffic network diagram with one-way streets.", fontsize=11)
                        # Ảnh nội dung thật (~18% diện tích trang)
                        pg.insert_image(fitz.Rect(100, 180, 460, 430), stream=png_bytes)
                    elif pno == 4:
                        pg.insert_text(
                            (50, 130),
                            "Exercise 4. Prove linear independence of three vectors and verify basis dimension.\n"
                            "Table of experimental observations for least-squares linear and quadratic models.",
                            fontsize=11,
                        )
                        # Đường kẻ ngang bảng booktabs (chỉ có 5 đường ngang, không phải sơ đồ)
                        bt = pg.new_shape()
                        for y_pos in (220, 245, 270, 295, 320):
                            bt.draw_line((60, y_pos), (500, y_pos))
                        bt.finish(color=(0, 0, 0), width=0.6)
                        bt.commit()
                    elif pno == 5:
                        pg.insert_text(
                            (50, 130),
                            "Exercise 10. Electrical circuit diagram with voltage sources and branch currents.",
                            fontsize=11,
                        )
                        # Vẽ mạch vector phức tạp (nhiều đường chéo + đường tròn nguồn)
                        for k in range(8):
                            circ = pg.new_shape()
                            circ.draw_line((100 + k * 25, 220), (120 + k * 25, 260))
                            circ.draw_line((120 + k * 25, 260), (140 + k * 25, 220))
                            circ.finish(color=(0, 0, 0), width=1.0)
                            circ.commit()
                        for cx in (160, 320):
                            node = pg.new_shape()
                            node.draw_circle((cx, 340), 22)
                            node.finish(color=(0, 0, 0), width=1.2)
                            node.commit()

                pdf.save(str(pdf_path))
            finally:
                pdf.close()

            report = ic.analyze_intake(
                [str(pdf_path)],
                query="linear algebra Gaussian elimination basis least-squares",
                budget_words=200,
            )
            flagged_pages = [d["page"] for d in report["diagram_pages_requiring_vision"]]
            self.assertEqual(flagged_pages, [3, 5])
            for d in report["diagram_pages_requiring_vision"]:
                self.assertLess(d["text_confidence"], 0.45)

            # Bằng chứng MMR phải khác rỗng và chỉ chọn từ các trang chữ sạch (không chọn trang 3, 5)
            self.assertGreater(len(report["selected_evidence"]), 0)
            selected_pages = {c["page"] for c in report["selected_evidence"]}
            self.assertTrue(selected_pages.isdisjoint({3, 5}))

    def test_borderless_booktabs_pdf_rubric_no_double_counting(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            base = pathlib.Path(tmpdir)
            rubric_pdf = base / "booktabs_rubric.pdf"
            pdf = fitz.open()
            try:
                p1 = pdf.new_page(width=595, height=842)
                p1.insert_text(
                    (50, 72),
                    "GRADING RUBRIC - LINEAR ALGEBRA\n"
                    "This rubric describes how Chapter 1: Solutions (9.0 points) of your report will be graded.\n"
                    "Exercise\n1\n2\n3\nTotal\nPoints\n2.5\n3.0\n3.5\n9.0\n",
                    fontsize=11,
                )
                p2 = pdf.new_page(width=595, height=842)
                p2.insert_text(
                    (50, 72),
                    "Exercise 1\n(2.5 points)\n"
                    "Criterion\nRequirement\nPoints\n"
                    "Determinant\nCompute det(A) by cofactor expansion\n1.0\n"
                    "Conclusion\nState condition for invertibility\n1.5\n\n"
                    "Exercise 2\n(3.0 points)\n"
                    "Criterion\nRequirement\nPoints\n"
                    "Row reduction\nExplicit Gaussian elimination steps\n1.5\n"
                    "Solution set\nCompare ranks and state free variables\n1.5\n\n"
                    "Exercise 3\n(3.5 points)\n"
                    "Criterion\nRequirement\nPoints\n"
                    "Gram-Schmidt\nCompute inner products explicitly\n1.75\n"
                    "Orthonormal basis\nNormalize vectors accurately\n1.75\n",
                    fontsize=10,
                )
                pdf.save(str(rubric_pdf))
            finally:
                pdf.close()

            report = ic.analyze_intake([str(rubric_pdf)])
            ra = report["rubric_audit"]
            self.assertEqual(ra["status"], "MATCH")
            self.assertTrue(ra["consistent"])
            self.assertTrue(ra["checksum_match"])
            self.assertEqual(len(ra["items"]), 3)
            # Đảm bảo tuyệt đối không cộng đúp bài cha (9.0) + tiêu chí con (9.0) thành 18.0
            self.assertEqual(ra["computed_total"], 9.0)
            self.assertEqual(ra["computed_sum"], 9.0)
            self.assertEqual(ra["declared_total"], 9.0)
            self.assertEqual(ra["delta"], 0.0)
            self.assertEqual(ra["discrepancy"], 0.0)
            self.assertEqual(ra["tier"], ic.TIER_AUTO_ACCEPT)

            # Kiểm tra thêm fallback cho rubric booktabs phẳng chỉ gồm dòng tiêu chí (không có Exercise cha)
            flat_pdf = base / "flat_booktabs_rubric.pdf"
            fpdf = fitz.open()
            try:
                fp = fpdf.new_page(width=595, height=842)
                fp.insert_text(
                    (50, 72),
                    "Total score: 5.0 points\n"
                    "Criterion\nRequirement\nPoints\n"
                    "Problem formulation\nWrite equations cleanly\n2.0\n"
                    "Verification\nCheck numerical solution\n3.0\n",
                    fontsize=11,
                )
                fpdf.save(str(flat_pdf))
            finally:
                fpdf.close()

            flat_ra = ic.analyze_intake([str(flat_pdf)])["rubric_audit"]
            self.assertEqual(flat_ra["status"], "MATCH")
            self.assertEqual(flat_ra["computed_total"], 5.0)
            self.assertEqual(flat_ra["declared_total"], 5.0)

    def test_multi_pattern_filename_rule_extraction(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            prompt_txt = pathlib.Path(tmpdir) / "submission_rules.txt"
            prompt_txt.write_text(
                "LINEAR ALGEBRA FINAL REPORT\n"
                "Submission guideline:\n"
                "- Filenames of the report files must be the Student IDs, for ex.,\n"
                "  * A group of one student with ID SV000001 will submit a report file named SV000001.pdf\n"
                "  * A group of two students will submit a report file named SV000001_SV000002.pdf\n",
                encoding="utf-8",
            )
            report = ic.analyze_intake([str(prompt_txt)])
            fn_spec = report["formatting_specs"]["filename_rule"]
            self.assertEqual(fn_spec["value"], "SV000001.pdf | SV000001_SV000002.pdf")
            self.assertEqual(fn_spec["tier"], ic.TIER_AUTO_ACCEPT)


if __name__ == "__main__":
    unittest.main()
