"""
Bộ kiểm thử đơn vị toàn diện cho gói Evaluation Lab của Thesis (`eval_lab`).

Phạm vi kiểm thử (toàn bộ chạy cách ly trong `tempfile.TemporaryDirectory()`):
- `discover_sample_corpus`: lọc bỏ giấy tờ cá nhân nhạy cảm (CCCD, hóa đơn, invoice,
  sơ yếu lý lịch...), bỏ qua tệp khóa `~$*`, thư mục `.git`, quá 2 cấp, cờ Windows
  ReparsePoint / OneDrive cloud-only, giữ tài liệu học thuật và ẩn danh PII.
- `run_regression_stress_suite`: kiểm định đủ 8 chế độ hồi quy (`R1`..`R8`),
  đối chiếu LOOCV Hat-matrix vs brute-force và xác minh JSON `allow_nan=False`.
- `generate_trial_perturbations` & `compute_stability_metrics`: kiểm tra tái lập theo seed,
  biến thiên lời nhắc/nhiễu và thống kê `mean`, `std`, `cv_percent`, `ci95`, `pass_at_1`, `pass_at_k`.
- `compare_with_baseline`: phát hiện chính xác `[REGRESSED]`, `[IMPROVED]` và `[STABLE]`.
- `run_evaluation_suite(trials=2)`: sinh đầy đủ `summary.json` (khớp hợp đồng Workbench),
  `BENCHMARK_REPORT.md` (UNI=0, PII=0) và 3 biểu đồ PNG 300 DPI hợp lệ qua `PIL.Image`.
- Tích hợp `eval_lab.server` (nếu đã sẵn sàng): `render_standalone_dashboard` và REST API.
"""
from __future__ import annotations

import copy
import json
import os
import pathlib
import stat
import sys
import tempfile
import threading
import unittest
from unittest import mock
import urllib.request

from PIL import Image

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from eval_lab import (
    AXIS_MAX_WEIGHTS,
    build_builtin_scenarios,
    compare_with_baseline,
    compute_stability_metrics,
    discover_sample_corpus,
    generate_trial_perturbations,
    is_sensitive_filename,
    redact_pii_text,
    run_evaluation_suite,
    run_regression_stress_suite,
)
from eval_lab.corpus_simulator import WIN_ATTR_RECALL_ON_DATA_ACCESS, WIN_ATTR_REPARSE_POINT


class TestCorpusDiscovery(unittest.TestCase):
    """Kiểm thử bộ tự động tìm tài liệu mẫu an toàn Windows và ẩn danh hóa."""

    def test_sensitive_filename_filtering_and_anonymization(self) -> None:
        with tempfile.TemporaryDirectory(prefix="eval_disc_") as tmpdir:
            root = pathlib.Path(tmpdir)

            # Tệp giấy tờ cá nhân nhạy cảm -> BẮT BUỘC bị loại
            for bad_name in (
                "cccd_mat_truoc.pdf",
                "invoice_2026.pdf",
                "Hóa đơn học phí.docx",
                "so_yeu_ly_lich.docx",
                "phieuthongtin_sv.txt",
                "san_luong_thang3.csv",
                "~$locked_draft.docx",
            ):
                (root / bad_name).write_text("dummy content", encoding="utf-8")

            # Thư mục bị loại trừ và độ sâu > 2 cấp
            (root / ".git").mkdir()
            (root / ".git" / "config.txt").write_text("git data", encoding="utf-8")
            deep_dir = root / "lvl1" / "lvl2" / "lvl3"
            deep_dir.mkdir(parents=True)
            (deep_dir / "too_deep.txt").write_text("quá sâu 3 cấp", encoding="utf-8")

            # Tài liệu học thuật hợp lệ trong phạm vi 0..2 cấp (kèm chuỗi PII để kiểm tra che dấu)
            (root / "lab3_bai_thuc_hanh.txt").write_text(
                "Báo cáo thực hành Lab 3: Cài đặt hàng đợi ưu tiên. "
                "Liên hệ student@example.edu tại C:\\Users\\DemoUser\\Docs\\lab3.txt MSSV: 52200199.",
                encoding="utf-8",
            )
            sub1 = root / "lvl1"
            (sub1 / "network_exam_vlsm.md").write_text(
                "Đề thi Mạng máy tính: Câu 1 (4 điểm) chia mạng con VLSM. Câu 2 (6 điểm) cấu hình OSPF.",
                encoding="utf-8",
            )
            sub2 = root / "lvl1" / "lvl2"
            (sub2 / "regression_sample.csv").write_text(
                "x,y\n1,2.1\n2,4.0\n3,6.2\n4,8.1\n5,9.9\n",
                encoding="utf-8",
            )

            found = discover_sample_corpus([tmpdir], max_files=20, anonymize=True)
            labels = [item["display_label"] for item in found]
            exts = sorted(item["extension"] for item in found)

            self.assertEqual(len(found), 3, f"Kỳ vọng đúng 3 tệp học thuật, nhận được: {labels}")
            self.assertEqual(exts, [".csv", ".md", ".txt"])
            for item in found:
                self.assertTrue(item["display_label"].startswith("discovered_sample_"))
                self.assertTrue(item["anonymized"])
                self.assertNotIn("DemoUser", item["preview"])
                self.assertNotIn("student@example.edu", item["preview"])
                self.assertNotIn("52200199", item["preview"])

            # Kiểm tra chế độ anonymize=False giữ tên tệp gốc nhưng vẫn lọc giấy tờ nhạy cảm
            found_raw = discover_sample_corpus([tmpdir], max_files=20, anonymize=False)
            raw_names = {item["display_label"] for item in found_raw}
            self.assertEqual(
                raw_names,
                {"lab3_bai_thuc_hanh.txt", "network_exam_vlsm.md", "regression_sample.csv"},
            )

    def test_windows_reparse_point_and_onedrive_cloud_only_skipped(self) -> None:
        """Xác minh cờ NTFS ReparsePoint (0x0400) và OneDrive cloud-only bị bỏ qua an toàn."""
        with tempfile.TemporaryDirectory(prefix="eval_winattr_") as tmpdir:
            root = pathlib.Path(tmpdir)
            normal_f = root / "normal_essay.txt"
            cloud_f = root / "cloud_only_report.txt"
            reparse_f = root / "junction_doc.txt"
            for fp in (normal_f, cloud_f, reparse_f):
                fp.write_text("Tiểu luận triết học và phương pháp học tập.", encoding="utf-8")

            orig_lstat = pathlib.Path.lstat

            class _FakeStat:
                def __init__(self, real_st: os.stat_result, attrs: int) -> None:
                    self.st_mode = real_st.st_mode
                    self.st_size = real_st.st_size
                    self.st_file_attributes = attrs

            def _patched_lstat(path_self: pathlib.Path):
                real = orig_lstat(path_self)
                if path_self.name == "cloud_only_report.txt":
                    return _FakeStat(real, WIN_ATTR_RECALL_ON_DATA_ACCESS)
                if path_self.name == "junction_doc.txt":
                    return _FakeStat(real, WIN_ATTR_REPARSE_POINT)
                return real

            with mock.patch.object(pathlib.Path, "lstat", _patched_lstat):
                found = discover_sample_corpus([tmpdir], max_files=10, anonymize=False)

            names = [item["display_label"] for item in found]
            self.assertEqual(names, ["normal_essay.txt"])
            self.assertTrue(is_sensitive_filename("CCCD_scan.pdf"))
            self.assertTrue(is_sensitive_filename("Hóa đơn tiền điện.pdf"))
            self.assertFalse(is_sensitive_filename("Bao_cao_hoi_quy.docx"))
            self.assertNotIn("secret@mail.com", redact_pii_text("Email: secret@mail.com"))


class TestRegressionStressAndStability(unittest.TestCase):
    """Kiểm thử 8 chế độ stress hồi quy, đa lần thử và đối chiếu baseline."""

    def test_eight_regression_stress_regimes_all_json_finite_and_pass(self) -> None:
        regimes = run_regression_stress_suite()
        self.assertEqual(len(regimes), 8)

        # Bắt buộc 100% hữu hạn khi xuất JSON allow_nan=False
        serialized = json.dumps(regimes, ensure_ascii=False, allow_nan=False)
        self.assertGreater(len(serialized), 500)

        by_id = {r["regime_id"]: r for r in regimes}
        expected_ids = [
            "R1_clean_linear",
            "R2_quadratic_curvature",
            "R3_anscombe_outlier",
            "R4_extreme_leverage",
            "R5_severe_multicollinearity",
            "R6_noiseless_collinear_scale",
            "R7_missing_nan_dirty",
            "R8_small_sample_saturated",
        ]
        self.assertEqual(list(by_id.keys()), expected_ids)

        # Kiểm tra từng chế độ trọng yếu
        self.assertEqual(by_id["R1_clean_linear"]["fallbacks_triggered"], [])
        self.assertEqual(by_id["R2_quadratic_curvature"]["selected_degree_bic"], 2)
        self.assertEqual(by_id["R2_quadratic_curvature"]["selected_degree_loocv"], 2)
        self.assertTrue(
            any(fb in by_id["R3_anscombe_outlier"]["fallbacks_triggered"] for fb in ("huber", "ransac"))
        )
        self.assertTrue(
            any(fb in by_id["R4_extreme_leverage"]["fallbacks_triggered"] for fb in ("huber", "ransac")),
            f"R4 phải kích hoạt huber/ransac chống leverage masking, nhận: {by_id['R4_extreme_leverage']['fallbacks_triggered']}",
        )
        self.assertIn("ridge", by_id["R5_severe_multicollinearity"]["fallbacks_triggered"])
        self.assertGreater(by_id["R5_severe_multicollinearity"]["max_vif"], 50.0)
        self.assertNotIn("huber", by_id["R6_noiseless_collinear_scale"]["fallbacks_triggered"])
        self.assertNotIn("ransac", by_id["R6_noiseless_collinear_scale"]["fallbacks_triggered"])
        self.assertEqual(by_id["R7_missing_nan_dirty"]["n"], 10)
        self.assertGreaterEqual(len(by_id["R7_missing_nan_dirty"]["warnings"]), 1)
        self.assertIsNone(by_id["R8_small_sample_saturated"]["loocv_rmse"])
        self.assertGreaterEqual(len(by_id["R8_small_sample_saturated"]["warnings"]), 1)

        # Kiểm tra toàn bộ 8 chế độ đạt chuẩn và đủ khóa vẽ SVG
        for rid, rec in by_id.items():
            self.assertTrue(rec["passed"], f"Chế độ {rid} không đạt: checks={rec['checks']}")
            for key in ("x_plot", "y_plot", "ols_curve_x", "ols_curve_y", "residuals", "fitted", "fallback_curves"):
                self.assertIn(key, rec)
            self.assertGreater(len(rec["ols_curve_x"]), 10)
            self.assertEqual(len(rec["ols_curve_x"]), len(rec["ols_curve_y"]))

    def test_trial_perturbations_reproducible_and_stability_metrics(self) -> None:
        scenarios = build_builtin_scenarios()
        self.assertEqual(len(scenarios), 7)

        t_a = generate_trial_perturbations(scenarios[2], num_trials=6, seed=123)
        t_b = generate_trial_perturbations(scenarios[2], num_trials=6, seed=123)
        self.assertEqual(len(t_a), 6)
        self.assertEqual(t_a[0]["perturbation"], "baseline")
        self.assertEqual([t["perturbation"] for t in t_a], [t["perturbation"] for t in t_b])
        self.assertEqual([t["simulated_prompt"] for t in t_a], [t["simulated_prompt"] for t in t_b])
        self.assertEqual(len({t["perturbation"] for t in t_a}), 6)

        stats_map = compute_stability_metrics(
            scores=[92.0, 94.0, 90.0, 93.0, 91.0],
            passed_flags=[True, True, True, True, True],
            strict_flags=[True, True, True, True, True],
            seed=42,
        )
        self.assertAlmostEqual(stats_map["mean_score"], 92.0, places=2)
        self.assertGreater(stats_map["std_score"], 0.0)
        self.assertGreater(stats_map["cv_percent"], 0.0)
        self.assertLessEqual(stats_map["ci95_low"], stats_map["mean_score"])
        self.assertGreaterEqual(stats_map["ci95_high"], stats_map["mean_score"])
        self.assertEqual(stats_map["pass_at_1"], 1.0)
        self.assertEqual(stats_map["pass_at_k"], 1.0)
        self.assertTrue(stats_map["all_trials_consistent"])

    def test_compare_with_baseline_detects_regressed_improved_and_stable(self) -> None:
        with tempfile.TemporaryDirectory(prefix="eval_base_") as tmpdir:
            base_path = pathlib.Path(tmpdir) / "baseline.json"
            base_summary = {
                "run_id": "eval_base_01",
                "overall": {
                    "mean_score": 94.0,
                    "pass_at_k": 1.0,
                    "strict_check_docx_pass_rate": 1.0,
                },
                "axes_summary": {k: {"max": v, "mean": round(v * 0.94, 2)} for k, v in AXIS_MAX_WEIGHTS.items()},
                "scenarios": [
                    {"scenario_id": "network_exam", "title": "Mạng", "mean_score": 94.0},
                ],
                "regression_regimes": [
                    {"regime_id": "R1_clean_linear", "passed": True},
                    {"regime_id": "R4_extreme_leverage", "passed": True},
                ],
            }
            base_path.write_text(json.dumps(base_summary, allow_nan=False), encoding="utf-8")

            # Trường hợp 1: Ổn định
            stable_diff = compare_with_baseline(copy.deepcopy(base_summary), base_path)
            self.assertEqual(stable_diff["status"], "STABLE")
            self.assertEqual(stable_diff["tag"], "[STABLE]")

            # Trường hợp 2: Thoái lui (tụt điểm & 1 chế độ hồi quy FAIL)
            regressed_sum = copy.deepcopy(base_summary)
            regressed_sum["overall"]["mean_score"] = 88.5
            regressed_sum["scenarios"][0]["mean_score"] = 86.0
            regressed_sum["regression_regimes"][1]["passed"] = False
            reg_diff = compare_with_baseline(regressed_sum, base_path)
            self.assertEqual(reg_diff["status"], "REGRESSED")
            self.assertEqual(reg_diff["tag"], "[REGRESSED]")
            self.assertGreaterEqual(len(reg_diff["regressions"]), 2)

            # Trường hợp 3: Cải thiện
            improved_sum = copy.deepcopy(base_summary)
            improved_sum["overall"]["mean_score"] = 97.5
            improved_sum["scenarios"][0]["mean_score"] = 98.0
            imp_diff = compare_with_baseline(improved_sum, base_path)
            self.assertEqual(imp_diff["status"], "IMPROVED")
            self.assertEqual(imp_diff["tag"], "[IMPROVED]")
            self.assertGreaterEqual(len(imp_diff["improvements"]), 1)


class TestEvaluationSuiteEndToEnd(unittest.TestCase):
    """Kiểm thử chạy toàn trình `run_evaluation_suite(trials=2)`, 3 biểu đồ PNG và Workbench (nếu có)."""

    def test_run_evaluation_suite_outputs_charts_and_optional_workbench(self) -> None:
        with tempfile.TemporaryDirectory(prefix="eval_e2e_") as tmpdir:
            tmp = pathlib.Path(tmpdir)
            sample_dir = tmp / "samples"
            sample_dir.mkdir()
            (sample_dir / "cccd_ca_nhan.pdf").write_text("blocked", encoding="utf-8")
            (sample_dir / "sample_lab_sheet.txt").write_text(
                "Báo cáo thực hành Lab 2: Lập trình cấu trúc dữ liệu.\n"
                "Câu 1 (4 điểm): Mục tiêu và môi trường thực hành.\n"
                "Câu 2 (6 điểm): Mã nguồn và bảng test case kiểm thử.\n"
                "Tổng điểm: 10 điểm.\n",
                encoding="utf-8",
            )

            out_dir = tmp / "runs" / "latest"
            baseline_file = tmp / "baseline.json"

            summary = run_evaluation_suite(
                scan_dirs=[str(sample_dir)],
                trials=2,
                with_pdf=False,
                out_dir=str(out_dir),
                save_baseline_path=str(baseline_file),
                seed=42,
                only_builtin=False,
                anonymize=True,
            )

            # 1. Xác minh tệp đầu ra tồn tại & hợp đồng JSON khớp 100%
            summary_path = out_dir / "summary.json"
            report_path = out_dir / "BENCHMARK_REPORT.md"
            self.assertTrue(summary_path.is_file())
            self.assertTrue(report_path.is_file())
            self.assertTrue(baseline_file.is_file())

            loaded = json.loads(summary_path.read_text(encoding="utf-8"))
            json.dumps(loaded, allow_nan=False)

            for req_key in (
                "run_id",
                "created_at",
                "config",
                "overall",
                "stages",
                "axes_summary",
                "scenarios",
                "regression_regimes",
                "baseline_diff",
                "charts",
            ):
                self.assertIn(req_key, loaded)

            self.assertEqual(len(loaded["stages"]), 5)
            self.assertEqual(len(loaded["axes_summary"]), 6)
            self.assertAlmostEqual(
                sum(v["max"] for v in loaded["axes_summary"].values()),
                100.0,
                places=2,
            )
            self.assertEqual(loaded["overall"]["builtin_scenarios_count"], 7)
            self.assertEqual(loaded["overall"]["discovered_samples_count"], 1)
            self.assertEqual(loaded["overall"]["total_scenarios"], 8)
            self.assertEqual(loaded["overall"]["total_trials"], 16)
            self.assertEqual(len(loaded["regression_regimes"]), 8)
            self.assertGreaterEqual(loaded["overall"]["mean_score"], 85.0)
            self.assertGreaterEqual(loaded["overall"]["strict_check_docx_pass_rate"], 0.95)
            self.assertEqual(loaded["overall"]["regression_regimes_passed"], 8)

            # Kiểm tra báo cáo Markdown trung tính & không lộ PII
            md_txt = report_path.read_text(encoding="utf-8")
            self.assertIn("R1_clean_linear", md_txt)
            self.assertIn("R8_small_sample_saturated", md_txt)
            self.assertNotIn("cccd_ca_nhan", md_txt.lower())
            self.assertNotIn("c:\\users\\", md_txt.lower())

            # 2. Kiểm tra đủ 3 biểu đồ PNG 300 DPI hợp lệ qua PIL.Image
            for chart_key in (
                "stage_waterfall_and_axes",
                "trial_stability_boxplot",
                "regression_regimes_grid",
            ):
                chart_path = out_dir / loaded["charts"][chart_key]
                self.assertTrue(chart_path.is_file(), f"Thiếu biểu đồ: {chart_path}")
                with Image.open(chart_path) as im:
                    im.verify()
                with Image.open(chart_path) as im2:
                    w, h = im2.size
                    self.assertGreaterEqual(w, 1200, f"Ảnh {chart_key} quá nhỏ: {w}x{h}")
                    self.assertGreaterEqual(h, 800, f"Ảnh {chart_key} quá nhỏ: {w}x{h}")

            # 3. Nếu eval_lab/server.py đã sẵn sàng, kiểm thử thêm dashboard tĩnh + REST server
            try:
                from eval_lab import server as wb_server
            except ImportError:
                return

            html_standalone = wb_server.render_standalone_dashboard(summary)
            self.assertIn("__PRELOADED_SUMMARY__", html_standalone)
            self.assertIn("<html", html_standalone.lower())
            self.assertTrue((out_dir / "dashboard.html").is_file())

            httpd = wb_server.create_server(host="127.0.0.1", port=0, run_dir=str(out_dir))
            port = httpd.server_address[1]
            thread = threading.Thread(target=httpd.serve_forever, daemon=True)
            thread.start()
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/health", timeout=5) as resp:
                    self.assertEqual(resp.status, 200)
                    health = json.loads(resp.read().decode("utf-8"))
                    self.assertTrue(health.get("ok"))

                with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/latest", timeout=5) as resp:
                    self.assertEqual(resp.status, 200)
                    latest_payload = json.loads(resp.read().decode("utf-8"))
                    self.assertEqual(latest_payload.get("run_id"), summary["run_id"])
            finally:
                httpd.shutdown()
                httpd.server_close()
                thread.join(timeout=3)


if __name__ == "__main__":
    unittest.main()
