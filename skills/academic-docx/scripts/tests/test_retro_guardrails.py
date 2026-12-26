"""Bộ kiểm thử hồi quy từ phiên Retrospective (/retro):
- Khói kiểm tra (--help) cho toàn bộ CLI scripts để chặn triệt để lỗi argparse '%' trên Python 3.14+.
- Đồng bộ alias CLI (--docx / --target / --pdf / --json-out / --read-only / --as-is / --check-citation).
- Chiều ngược song ánh trích dẫn APA & IEEE (orphan references khi có 0 in-text citation).
- Kỷ luật chữ viết tắt chưa giải nghĩa trong thân bài (SST, BĐSC) và khai báo thừa trong Danh mục viết tắt.
- Phát hiện Mục lục / Danh mục hình bảng gõ tĩnh thiếu trường động Word TOC.
- Phát hiện gộp các phép biến đổi sơ cấp dòng phụ thuộc tuần tự (WAW / RAW) trên cùng một mũi tên khử Gauss.
- Nhận diện bảng 1x1 tô nền / viền trái là hộp Callout trong integrity.ingest.
- Tra cứu sách giáo khoa qua Open Library phát hiện thiếu đồng tác giả ấn bản mới.
"""
from __future__ import annotations

import json
import pathlib
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

import docx
import fitz
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
REFS_DIR = SCRIPTS_DIR.parent / "references"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import audit_pdfs
import check_docx as cd
import docx_helpers as dh
import export_pdf
import inspect_docx
import source_catalog as sc
from integrity import analyze_ai_writing, parse_document


class TestRetroCliGuardrails(unittest.TestCase):
    """Đảm bảo toàn bộ CLI chạy --help sạch lỗi và chấp nhận alias thống nhất."""

    def test_all_cli_scripts_pass_help_smoke_test(self) -> None:
        cli_rel_paths = [
            "check_docx.py",
            "inspect_docx.py",
            "export_pdf.py",
            "audit_pdfs.py",
            "source_catalog.py",
            "style_calibration.py",
            "templates_gallery.py",
            "intake_confidence.py",
            "integrity/cli.py",
            "eval_lab/cli.py",
            "eval_lab/server.py",
        ]
        for rel in cli_rel_paths:
            script_p = SCRIPTS_DIR / rel
            proc = subprocess.run(
                [sys.executable, str(script_p), "--help"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            self.assertEqual(proc.returncode, 0, f"{rel} --help thất bại:\n{proc.stderr}")

    def test_unified_cli_aliases_and_json_outputs(self) -> None:
        # 1. export_pdf --as-is / --read-only không bắt buộc --author / --title
        ep_args = export_pdf.parse_args(["--docx", "demo.docx", "--pdf", "demo.pdf", "--as-is"])
        self.assertTrue(ep_args.as_is)
        self.assertEqual(ep_args.docx, "demo.docx")

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = pathlib.Path(tmpdir)
            docx_p = tmp / "sample.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_heading_numbered(doc, "1. GIỚI THIỆU", level=1)
            dh.add_plain_paragraph(doc, "Đoạn văn kiểm tra đồng bộ tham số dòng lệnh.")
            doc.save(str(docx_p))
            dh.sanitize_docx_package(str(docx_p), author="Tác giả Mẫu", title="Kiểm thử CLI", subject="TEST")

            # 2. inspect_docx --docx
            insp_out = tmp / "insp.txt"
            p_insp = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "inspect_docx.py"), "--docx", str(docx_p), "--out", str(insp_out)],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(p_insp.returncode, 0, p_insp.stderr)
            self.assertTrue(insp_out.is_file())

            # 3. check_docx --docx --json-out
            chk_json = tmp / "check.json"
            p_chk = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "check_docx.py"),
                    "--docx",
                    str(docx_p),
                    "--json-out",
                    str(chk_json),
                    "--strict",
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(p_chk.returncode, 0, p_chk.stderr)
            chk_payload = json.loads(chk_json.read_text(encoding="utf-8"))
            self.assertTrue(chk_payload["passed"])

            # 4. audit_pdfs --pdf --json-out
            pdf_p = tmp / "sample.pdf"
            fdoc = fitz.open()
            pg = fdoc.new_page()
            pg.insert_text((72, 72), "Trang PDF kiem thu tham so json-out.")
            fdoc.save(str(pdf_p))
            fdoc.close()

            pdf_json = tmp / "pdf_audit.json"
            png_dir = tmp / "pngs"
            p_pdf = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "audit_pdfs.py"),
                    "--pdf",
                    str(pdf_p),
                    "--out",
                    str(png_dir),
                    "--json-out",
                    str(pdf_json),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(p_pdf.returncode, 0, p_pdf.stderr)
            pdf_payload = json.loads(pdf_json.read_text(encoding="utf-8"))
            self.assertEqual(pdf_payload["read_integrity"]["verdict"], "PASS")


class TestRetroBlindSpotFixes(unittest.TestCase):
    """Kiểm chứng trực tiếp 5 lỗ hổng phát hiện từ đợt kiểm toán báo cáo thực tế."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.cliches = cd.load_cliches_from_style_doc(REFS_DIR / "style_de_ai.md")

    def test_orphan_apa_and_ieee_references_caught_when_zero_intext_citations(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = pathlib.Path(tmpdir)
            # APA orphan references (0 in-text citations)
            p_apa = tmp / "orphan_apa.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_heading_numbered(doc, "1. LỜI GIẢI", level=1)
            dh.add_plain_paragraph(doc, "Bài giải trình bày phép khử Gauss nhưng không trích dẫn nguồn nào trong bài.")
            dh.add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(
                doc,
                [
                    "Larson, R. (2017). Elementary linear algebra (8th ed.). Cengage Learning.",
                    "Lay, D. C., Lay, S. R., & McDonald, J. J. (2021). Linear algebra and its applications (6th ed.). Pearson.",
                ],
            )
            doc.save(str(p_apa))
            issues_apa = cd.check_docx(p_apa, cliches=self.cliches)
            self.assertEqual(len(issues_apa["citation_bijection"]), 2)
            self.assertTrue(all("orphan_reference" in m for m in issues_apa["citation_bijection"]))

            # IEEE orphan references (0 in-text citations)
            p_ieee = tmp / "orphan_ieee.docx"
            doc2 = docx.Document()
            dh.configure_normal_style(doc2)
            dh.add_heading_numbered(doc2, "1. MỞ ĐẦU", level=1)
            dh.add_plain_paragraph(doc2, "Đoạn mở đầu không có dấu ngoặc vuông trích dẫn IEEE nào.")
            dh.add_heading_numbered(doc2, "TÀI LIỆU THAM KHẢO", level=1)
            dh.add_reference_list(doc2, ["[1] R. Larson, Elementary Linear Algebra, 8th ed. Cengage, 2017."])
            doc2.save(str(p_ieee))
            issues_ieee = cd.check_docx(p_ieee, cliches=self.cliches)
            self.assertTrue(any("[1]" in m for m in issues_ieee["citation_bijection"]))

    def test_unused_glossary_acronyms_undefined_body_acronyms_and_static_toc_caught(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p = pathlib.Path(tmpdir) / "glossary_and_toc.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            dh.add_plain_paragraph(doc, "MỤC LỤC", bold=True, first_line_cm=0)
            dh.add_plain_paragraph(doc, "CHƯƠNG 1. LỜI GIẢI\t1", first_line_cm=0)
            dh.add_plain_paragraph(doc, "DANH MỤC HÌNH VẼ", bold=True, first_line_cm=0)
            dh.add_plain_paragraph(doc, "Hình 1.1: Sơ đồ minh họa.\t1", first_line_cm=0)
            dh.add_plain_paragraph(doc, "DANH MỤC CÁC CHỮ VIẾT TẮT", bold=True, first_line_cm=0)
            dh.add_plain_paragraph(doc, "RREF\tDạng bậc thang rút gọn theo dòng", first_line_cm=0)
            dh.add_plain_paragraph(doc, "KCL\tĐịnh luật dòng điện tại nút", first_line_cm=0)

            dh.add_heading_numbered(doc, "CHƯƠNG 1. LỜI GIẢI", level=1)
            dh.add_plain_paragraph(
                doc,
                "Áp dụng hai định luật mạch điện (KCL, KVL) kết hợp phép BĐSC dòng và chỉ số SST = 1.612.",
            )
            doc.save(str(p))

            issues = cd.check_docx(p, cliches=self.cliches)
            self.assertTrue(any("static_toc" in m for m in issues["static_captions"]))
            self.assertTrue(any("static_tof" in m for m in issues["static_captions"]))
            acr_msgs = "\n".join(issues["acronym_discipline"])
            self.assertIn("unused_glossary_acronym", acr_msgs)
            self.assertIn("RREF", acr_msgs)
            self.assertNotIn("unused_glossary_acronym] Chữ viết tắt 'KCL'", acr_msgs)
            self.assertIn("'BĐSC'", acr_msgs)
            self.assertIn("'SST'", acr_msgs)

    @staticmethod
    def _build_omml_ero_arrow(rows_of_clauses: list[str]) -> OxmlElement:
        """Tạo khối <m:oMath><m:limUpp> biểu diễn mũi tên biến đổi dòng giống Word."""
        om = OxmlElement("m:oMath")
        lim_upp = OxmlElement("m:limUpp")
        e_el = OxmlElement("m:e")
        r_arr = OxmlElement("m:r")
        t_arr = OxmlElement("m:t")
        t_arr.text = " → "
        r_arr.append(t_arr)
        e_el.append(r_arr)
        lim_el = OxmlElement("m:lim")
        mat = OxmlElement("m:m")
        for line in rows_of_clauses:
            mr = OxmlElement("m:mr")
            me = OxmlElement("m:e")
            mr_run = OxmlElement("m:r")
            mt = OxmlElement("m:t")
            mt.text = line
            mr_run.append(mt)
            me.append(mr_run)
            mr.append(me)
            mat.append(mr)
        lim_el.append(mat)
        lim_upp.append(e_el)
        lim_upp.append(lim_el)
        om.append(lim_upp)
        return om

    def test_sequential_packed_ero_detected_while_parallel_ero_passes(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = pathlib.Path(tmpdir)
            # 1. Valid parallel ERO -> 0 lỗi
            p_ok = tmp / "parallel_ero.docx"
            doc_ok = docx.Document()
            dh.configure_normal_style(doc_ok)
            p1 = doc_ok.add_paragraph()
            p1._element.append(self._build_omml_ero_arrow(["R₂ ← R₂ − 3R₁", "R₃ ← R₃ + 3R₁", "R₄ ← R₄ − R₁"]))
            doc_ok.save(str(p_ok))
            issues_ok = cd.check_docx(p_ok, cliches=self.cliches)
            self.assertFalse(any("sequential_ero_packed" in m for m in issues_ok["omml_and_visual_hygiene"]))

            # 2. Invalid sequential EROs (RAW + WAW) -> phải bắt đủ cả hai
            p_bad = tmp / "sequential_ero.docx"
            doc_bad = docx.Document()
            dh.configure_normal_style(doc_bad)
            p_raw = doc_bad.add_paragraph()
            p_raw._element.append(self._build_omml_ero_arrow(["R₁ ← −R₁; R₂ ← R₂ − 2R₁", "R₃ ← R₃ − 2R₁"]))
            p_waw = doc_bad.add_paragraph()
            p_waw._element.append(self._build_omml_ero_arrow(["R₂ ← R₂ − 3R₁; R₃ ← R₃ − 11R₁", "R₃ ← R₃ − 6R₂"]))
            doc_bad.save(str(p_bad))
            issues_bad = cd.check_docx(p_bad, cliches=self.cliches)
            ero_hits = [m for m in issues_bad["omml_and_visual_hygiene"] if "sequential_ero_packed" in m]
            self.assertEqual(len(ero_hits), 2)

    def test_single_cell_shaded_callout_table_counted_by_ingest_and_ai_detector(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p = pathlib.Path(tmpdir) / "callout_tables.docx"
            doc = docx.Document()
            dh.configure_normal_style(doc)
            for idx in range(1, 5):
                dh.add_heading_numbered(doc, f"1.{idx} Bài tập {idx}", level=2)
                dh.add_plain_paragraph(doc, "Trình bày bước biến đổi trung gian ngắn gọn.")
                tbl = doc.add_table(rows=1, cols=1)
                cell = tbl.cell(0, 0)
                cell.text = f"Kết luận: Nghiệm của bài {idx} hoàn toàn thỏa mãn."
                tc_pr = cell._tc.get_or_add_tcPr()
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:fill"), "EEF4FA")
                tc_pr.append(shd)
            doc.save(str(p))

            parsed = parse_document(p)
            audit = analyze_ai_writing(parsed)
            self.assertGreaterEqual(audit["subscores"]["structural_rigidity"]["metrics"]["callout_sections"], 4)

    def test_openlibrary_textbook_verification_flags_missing_coauthor(self) -> None:
        raw = "Anton, H., & Rorres, C. (2019). Elementary linear algebra: Applications version (12th ed.). John Wiley & Sons."
        parsed = sc.parse_raw_reference_string(raw)
        self.assertEqual(parsed["year"], "2019")
        self.assertEqual(len(parsed["authors"]), 2)

        oa_empty = {"results": []}
        ol_hit = {
            "docs": [
                {
                    "title": "Elementary Linear Algebra",
                    "subtitle": "Applications Version",
                    "author_name": ["Howard Anton", "Chris Rorres", "Anton Kaul"],
                }
            ]
        }
        with mock.patch.object(sc, "_fetch_json_url", side_effect=[oa_empty, ol_hit]):
            res = sc.verify_reference_online(parsed)
            self.assertEqual(res["status"], "verified")
            self.assertEqual(res["matched_provider"], "openlibrary")
            self.assertEqual(res.get("missing_coauthors"), ["kaul"])
            self.assertTrue(any("kaul" in w.lower() for w in res["warnings"]))


if __name__ == "__main__":
    unittest.main()
