"""
Bộ kiểm thử đơn vị (unittest) cho mandatory_rules.toml, quick_sources.toml và source_catalog.py.

Lưu ý:
- Toàn bộ tệp tạm phát sinh khi kiểm thử nằm trong tempfile.TemporaryDirectory().
- Không chứa đường dẫn cục bộ hay thông tin định danh cá nhân (PII = 0).
"""
from __future__ import annotations

import io
import pathlib
import re
import sys
import tempfile
import tomllib
import unittest
from contextlib import redirect_stdout

TESTS_DIR = pathlib.Path(__file__).resolve().parent
SCRIPTS_DIR = TESTS_DIR.parent
SKILL_ROOT = SCRIPTS_DIR.parent
REFERENCES_DIR = SKILL_ROOT / "references"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import source_catalog  # noqa: E402

EXPECTED_GENRES = {
    "thesis_capstone",
    "essay_political_social",
    "case_study_econ_biz",
    "research_imrad",
    "literature_review",
    "data_regression_report",
    "software_project",
    "lab_report",
    "math_stem_solutions",
    "network_exam",
    "internship_report",
    "presentation_handout",
    "exam_answer_sheet",
}

EXPECTED_DOMAINS = {
    "linear_algebra",
    "calculus_analysis",
    "probability_statistics_regression",
    "algorithms_cs",
    "operating_systems_networks",
    "databases_software_eng",
    "machine_learning_ai",
    "political_theory_vn",
    "research_methodology_standards",
}

EXPECTED_UPRIGHT_OPERATORS = {
    "sin", "cos", "tan", "cot",
    "ln", "log", "exp", "lim",
    "sup", "inf", "max", "min",
    "det", "rank", "tr", "diag",
    "ker", "dim",
}


class TestMandatoryRules(unittest.TestCase):
    """Kiểm định cấu trúc và tính toàn vẹn của references/mandatory_rules.toml."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.rules_path = REFERENCES_DIR / "mandatory_rules.toml"
        cls.data = tomllib.loads(cls.rules_path.read_text(encoding="utf-8"))

    def test_global_invariants_present_and_valid(self) -> None:
        inv = self.data.get("global_invariants", {})
        self.assertTrue(EXPECTED_UPRIGHT_OPERATORS.issubset(set(inv.get("upright_math_operators", []))))
        self.assertEqual(inv.get("math_minus_unicode"), "U+2212")
        self.assertTrue(inv.get("require_number_unit_space"))
        self.assertEqual(inv.get("table_caption_position"), "above")
        self.assertEqual(inv.get("figure_caption_position"), "below")
        self.assertTrue(inv.get("require_citation_bijection"))

        nda_tokens = set(inv.get("nda_secret_patterns", []))
        for tok in ("API_KEY", "SECRET_KEY", "BEGIN RSA PRIVATE KEY", "password=", "Bearer ", "10.0.", "192.168."):
            self.assertIn(tok, nda_tokens)

    def test_all_13_genres_have_required_schema(self) -> None:
        genres = self.data.get("genres", {})
        self.assertEqual(set(genres.keys()), EXPECTED_GENRES)

        required_keys = {
            "display_name",
            "recommended_profile",
            "required_heading_groups",
            "min_references",
            "allowed_citation_styles",
            "require_toc",
            "require_abstract",
            "special_checks",
            "keywords",
        }
        for genre_id, spec in genres.items():
            with self.subTest(genre=genre_id):
                self.assertTrue(required_keys.issubset(set(spec.keys())))
                self.assertIsInstance(spec["display_name"], str)
                self.assertTrue(spec["display_name"].strip())
                self.assertIn(spec["recommended_profile"], ("A", "B"))
                self.assertIsInstance(spec["min_references"], int)
                self.assertGreaterEqual(spec["min_references"], 0)
                self.assertTrue(set(spec["allowed_citation_styles"]).issubset({"apa7", "ieee"}))
                self.assertGreaterEqual(len(spec["allowed_citation_styles"]), 1)
                self.assertIsInstance(spec["require_toc"], bool)
                self.assertIsInstance(spec["require_abstract"], bool)
                self.assertIsInstance(spec["special_checks"], list)
                self.assertIsInstance(spec["keywords"], list)
                self.assertGreaterEqual(len(spec["keywords"]), 5)

                groups = spec["required_heading_groups"]
                self.assertIsInstance(groups, list)
                self.assertGreaterEqual(len(groups), 1)
                for group in groups:
                    self.assertIsInstance(group, list)
                    self.assertGreaterEqual(len(group), 1)
                    for pattern in group:
                        re.compile(pattern, re.IGNORECASE)

    def test_special_checks_assigned_to_key_genres(self) -> None:
        genres = self.data["genres"]
        self.assertIn("apa_jars_stats", genres["data_regression_report"]["special_checks"])
        self.assertIn("regression_diagnostics", genres["data_regression_report"]["special_checks"])
        self.assertIn("srs_traceability", genres["software_project"]["special_checks"])
        self.assertIn("nda_secret_scan", genres["software_project"]["special_checks"])
        self.assertIn("nda_secret_scan", genres["internship_report"]["special_checks"])
        self.assertIn("prisma_flow", genres["literature_review"]["special_checks"])
        self.assertIn("background_theorem_bold", genres["math_stem_solutions"]["special_checks"])
        self.assertNotIn("nda_secret_scan", genres["network_exam"]["special_checks"])

    def test_types_readme_links_and_new_guides_exist(self) -> None:
        types_dir = REFERENCES_DIR / "types"
        for fname in (
            "thesis_capstone.md",
            "literature_review.md",
            "data_regression_report.md",
            "case_study_econ_biz.md",
            "README.md",
        ):
            self.assertTrue((types_dir / fname).is_file(), f"Thiếu tệp hướng dẫn thể loại: {fname}")

        readme_text = (types_dir / "README.md").read_text(encoding="utf-8")
        for genre_id in EXPECTED_GENRES:
            self.assertIn(f"`{genre_id}`", readme_text)

        # Mọi liên kết tương đối trong references/types/README.md phải trỏ tới tệp thật
        for rel_link in re.findall(r"\]\(([^)]+)\)", readme_text):
            if rel_link.startswith(("http://", "https://", "#")):
                continue
            target = (types_dir / rel_link).resolve()
            self.assertTrue(target.is_file(), f"Liên kết hỏng trong types/README.md: {rel_link}")


class TestISBNValidation(unittest.TestCase):
    """Kiểm định thuật toán chữ số kiểm tra toán học ISBN-10 và ISBN-13."""

    def test_valid_isbn13(self) -> None:
        self.assertTrue(source_catalog.validate_isbn("978-0-9802327-7-6"))
        self.assertTrue(source_catalog.validate_isbn("9781119578727"))
        self.assertTrue(source_catalog.validate_isbn("978-604-57-6594-4"))

    def test_valid_isbn10_numeric_and_x(self) -> None:
        self.assertTrue(source_catalog.validate_isbn("0-07-054235-X"))
        self.assertTrue(source_catalog.validate_isbn("0-321-57351-x"))
        self.assertTrue(source_catalog.validate_isbn("0471000051"))

    def test_invalid_isbns_rejected(self) -> None:
        invalid_cases = [
            "",
            "   ",
            "978-0-9802327-7-5",  # sai chữ số kiểm tra ISBN-13
            "0-07-054235-9",      # sai chữ số kiểm tra ISBN-10
            "123-4-5678901-2-3",  # tiền tố không phải 978/979
            "978-0-9802327-7",    # thiếu chữ số
            "ISBN 978-0-9802327-7-6",  # chứa chữ cái không hợp lệ
            "0-07-05423X-1",      # X không ở vị trí cuối
        ]
        for bad in invalid_cases:
            with self.subTest(isbn=bad):
                self.assertFalse(source_catalog.validate_isbn(bad))


class TestQuickSourcesCatalog(unittest.TestCase):
    """Kiểm định kho nguồn quick_sources.toml và các API tra cứu/định dạng."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.entries = source_catalog.load_catalog()
        cls.by_id = {e["id"]: e for e in cls.entries}

    def test_catalog_minimum_size_and_full_domain_coverage(self) -> None:
        self.assertGreaterEqual(len(self.entries), 40)
        domains_present = {e["domain"] for e in self.entries}
        self.assertEqual(domains_present, EXPECTED_DOMAINS)
        self.assertEqual(len(self.by_id), len(self.entries), "Phát hiện trùng lặp ID nguồn.")

    def test_100_percent_entries_and_isbns_valid(self) -> None:
        ok, report = source_catalog.verify_catalog()
        self.assertTrue(ok, f"Kho nguồn có lỗi: {report['failures']}")
        self.assertGreaterEqual(report["valid_isbn_count"], 35)

        for entry in self.entries:
            with self.subTest(source_id=entry.get("id")):
                entry_ok, errs = source_catalog.verify_citation_entry(entry)
                self.assertTrue(entry_ok, f"Lỗi ở {entry.get('id')}: {errs}")
                if entry.get("isbn"):
                    self.assertTrue(source_catalog.validate_isbn(entry["isbn"]))

    def test_verify_citation_entry_detects_faults(self) -> None:
        base = dict(self.by_id["strang_2016_la"])
        bad_isbn = dict(base, isbn="978-0-9802327-7-0")
        ok, errs = source_catalog.verify_citation_entry(bad_isbn)
        self.assertFalse(ok)
        self.assertTrue(any("ISBN" in e for e in errs))

        bad_doi = dict(base, doi="invalid-doi-123")
        ok2, errs2 = source_catalog.verify_citation_entry(bad_doi)
        self.assertFalse(ok2)
        self.assertTrue(any("DOI" in e for e in errs2))

        bad_dash = dict(base, title="Linear Algebra — Bad Em Dash")
        ok3, errs3 = source_catalog.verify_citation_entry(bad_dash)
        self.assertFalse(ok3)
        self.assertTrue(any("dash" in e.lower() for e in errs3))

    def test_search_sources_ranking_and_filters(self) -> None:
        reg_hits = source_catalog.search_sources(query="linear regression residuals", limit=5)
        self.assertGreaterEqual(len(reg_hits), 2)
        top_ids = [h["id"] for h in reg_hits[:3]]
        self.assertIn("montgomery_2021_regression", top_ids)

        # Tìm kiếm tiếng Việt không dấu
        vi_hits = source_catalog.search_sources(query="triet hoc mac lenin", language="vi", limit=5)
        self.assertGreaterEqual(len(vi_hits), 1)
        self.assertEqual(vi_hits[0]["id"], "bogddt_2021_triet")

        # Lọc theo lĩnh vực
        la_vi = source_catalog.search_sources(domain="linear_algebra", language="vi", limit=10)
        self.assertGreaterEqual(len(la_vi), 2)
        self.assertTrue(all(e["domain"] == "linear_algebra" and e["language"] == "vi" for e in la_vi))

        # Truy vấn không tồn tại trả về rỗng
        none_hits = source_catalog.search_sources(query="xqzvblorp998877", limit=5)
        self.assertEqual(none_hits, [])

    def test_format_citation_apa7_and_ieee(self) -> None:
        mont = self.by_id["montgomery_2021_regression"]
        apa_str = source_catalog.format_citation(mont, style="apa7")
        self.assertIn("Montgomery, D. C., Peck, E. A., & Vining, G. G. (2021).", apa_str)
        self.assertIn("*Introduction to Linear Regression Analysis* (6th ed.).", apa_str)
        self.assertIn("John Wiley & Sons.", apa_str)

        ieee_str = source_catalog.format_citation(mont, style="ieee", index=3)
        self.assertTrue(ieee_str.startswith("[3] D. C. Montgomery, E. A. Peck, and G. G. Vining,"))
        self.assertIn("*Introduction to Linear Regression Analysis*, 6th ed.", ieee_str)
        self.assertTrue(ieee_str.endswith("John Wiley & Sons, 2021."))

        prisma = self.by_id["page_2021_prisma"]
        prisma_apa = source_catalog.format_citation(prisma, style="apa7")
        self.assertIn("...", prisma_apa)
        self.assertIn("https://doi.org/10.1136/bmj.n71", prisma_apa)

        prisma_ieee = source_catalog.format_citation(prisma, style="ieee", index=1)
        self.assertIn("M. J. Page et al.", prisma_ieee)
        self.assertIn("doi: 10.1136/bmj.n71", prisma_ieee)

        triet = self.by_id["bogddt_2021_triet"]
        triet_apa = source_catalog.format_citation(triet, style="apa7")
        self.assertTrue(triet_apa.startswith("Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Triết học Mác - Lênin"))

    def test_format_intext_variants(self) -> None:
        self.assertEqual(
            source_catalog.format_intext(self.by_id["strang_2016_la"], style="apa7"),
            "(Strang, 2016)",
        )
        self.assertEqual(
            source_catalog.format_intext(self.by_id["anton_rorres_2014_la"], style="apa7"),
            "(Anton & Rorres, 2014)",
        )
        self.assertEqual(
            source_catalog.format_intext(self.by_id["montgomery_2021_regression"], style="apa7"),
            "(Montgomery et al., 2021)",
        )
        self.assertEqual(
            source_catalog.format_intext(self.by_id["do_cong_khanh_2010_dstt"], style="apa7"),
            "(Đỗ Công Khanh và cộng sự, 2010)",
        )
        self.assertEqual(
            source_catalog.format_intext(self.by_id["bogddt_2021_triet"], style="apa7"),
            "(Bộ Giáo dục và Đào tạo, 2021)",
        )
        self.assertEqual(
            source_catalog.format_intext(self.by_id["cormen_2022_clrs"], style="ieee", index=4),
            "[4]",
        )

    def test_docx_helpers_add_reference_list_compatibility(self) -> None:
        from docx import Document
        import docx_helpers

        citations = [
            source_catalog.format_citation(self.by_id["montgomery_2021_regression"], style="apa7"),
            source_catalog.format_citation(self.by_id["strang_2016_la"], style="ieee", index=1),
        ]
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = pathlib.Path(tmpdir) / "refs_test.docx"
            doc = Document()
            paras = docx_helpers.add_reference_list(doc, citations)
            doc.save(str(out_path))
            self.assertTrue(out_path.is_file())
            self.assertEqual(len(paras), 2)
            # Xác nhận cú pháp *nhan đề* được tách thành run in nghiêng
            self.assertTrue(any(r.italic for r in paras[0].runs))
            self.assertTrue(any(r.italic for r in paras[1].runs))

    def test_custom_catalog_in_tempdir_and_cli(self) -> None:
        sample_toml = """
[[sources]]
id = "sample_book_2024"
domain = "algorithms_cs"
language = "en"
type = "book"
authors = ["Cormen, T. H."]
year = 2022
title = "Introduction to Algorithms"
edition = "4th ed."
publisher = "The MIT Press"
isbn = "978-0-262-04630-5"
doi = ""
keywords = ["algorithms", "clrs"]
"""
        with tempfile.TemporaryDirectory() as tmpdir:
            cat_path = pathlib.Path(tmpdir) / "mini.toml"
            cat_path.write_text(sample_toml, encoding="utf-8")
            loaded = source_catalog.load_catalog(str(cat_path))
            self.assertEqual(len(loaded), 1)
            hits = source_catalog.search_sources(query="clrs", path=str(cat_path))
            self.assertEqual(len(hits), 1)

        buf = io.StringIO()
        with redirect_stdout(buf):
            rc_verify = source_catalog.main(["--verify-all"])
        self.assertEqual(rc_verify, 0)
        self.assertIn("PASS", buf.getvalue())

        buf2 = io.StringIO()
        with redirect_stdout(buf2):
            rc_query = source_catalog.main(["--query", "regression", "--style", "ieee", "--limit", "2"])
        self.assertEqual(rc_query, 0)
        self.assertIn("[1]", buf2.getvalue())


if __name__ == "__main__":
    unittest.main()
