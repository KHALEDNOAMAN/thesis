"""
Bộ kiểm thử đơn vị cho regression_engine.py và resilience.py.

Phạm vi kiểm thử:
- Hồi quy tuyến tính, đa thức bậc 2 và đa biến: nghiệm phân số chính xác khớp SVD < 1e-10,
  đồng nhất thức SST = SSR + SSE, chuẩn APA 7 JARS, xuất JSON và kiểm chứng chéo 3 lớp
  (bao gồm đối chiếu LOOCV ma trận Hat với brute-force fit lại n lần).
- Ngoại lai cực đoan: Cook's D phát hiện chính xác ngoại lai và tự kích hoạt Huber/RANSAC
  có sai số trên tập điểm sạch nhỏ hơn OLS.
- Đa cộng tuyến cao (x2 = 2*x1 + eps): VIF > 10 tự kích hoạt RidgeCV.
- Dự báo predict(): phát hiện ngoại suy (is_extrapolation == True) và biên PI rộng hơn CI.
- So sánh nhiều bậc mô hình (compare_regression_models) và vẽ đồ thị chẩn đoán PNG 300 DPI.
- Cơ chế resilience: retry_with_backoff, atomic_docx_operation (rollback & fallback _Updated.docx),
  safe_word_com_call (RPC_E_CALL_REJECTED, timeout, dọn ~$*), CrossVerifier cho hệ tuyến tính,
  chéo hóa ma trận và đối chiếu DOCX ↔ PDF.
"""
from __future__ import annotations

import json
import os
import pathlib
import sys
import tempfile
import time
import unittest
from unittest import mock

import docx
import fitz
import numpy as np

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from omml_builder import add_caption, make_tof_field_para
from regression_engine import (
    RegressionResult,
    compare_regression_models,
    fit_regression,
    plot_regression_diagnostics,
)
import resilience
from resilience import (
    CrossVerifier,
    RPC_E_CALL_REJECTED,
    atomic_docx_operation,
    retry_with_backoff,
    run_with_retry,
    safe_word_com_call,
)


class TestRegressionEngine(unittest.TestCase):
    """Kiểm thử động cơ hồi quy, chẩn đoán thống kê, kiểm định chéo và mô hình dự phòng."""

    def test_linear_and_quadratic_exact_fractions_and_cross_verification(self) -> None:
        """Kiểm tra hồi quy bậc 1 và bậc 2: phân số chính xác khớp SVD < 1e-10 và CrossVerifier PASS."""
        # Dữ liệu tuyến tính kinh điển (n = 10 <= 30, p = 2 <= 5)
        x_lin = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]
        y_lin = [2.2, 3.9, 6.1, 8.0, 10.2, 11.8, 14.1, 16.0, 18.2, 19.9]

        res1 = fit_regression(x_lin, y_lin, degree=1)
        self.assertIsInstance(res1, RegressionResult)
        self.assertEqual(res1.degree, 1)
        self.assertEqual(res1.n, 10)
        self.assertEqual(res1.p, 2)
        self.assertEqual(res1.df_model, 1)
        self.assertEqual(res1.df_resid, 8)

        # Kiểm tra phân rã phương sai SST == SSR + SSE
        self.assertAlmostEqual(res1.sst, res1.ssr + res1.sse, places=10)
        self.assertGreater(res1.r2, 0.99)
        self.assertIn("F(1, 8) =", res1.apa_jars_summary)
        self.assertIn("R^2 =", res1.apa_jars_summary)
        self.assertIn("RMSE =", res1.apa_jars_summary)

        # Kiểm tra exact_latex_steps dùng Fraction khớp nghiệm SVD < 1e-10
        exact1 = res1.exact_latex_steps
        self.assertTrue(exact1["is_exact"])
        self.assertIn(r"\begin{pmatrix}", exact1["xtx_latex"])
        self.assertIn(r"\begin{pmatrix}", exact1["xty_latex"])
        self.assertIn(r"\hat{\beta}", exact1["beta_latex"])
        self.assertIn(r"\hat{y} =", exact1["equation_latex"])
        for b_exact, b_svd in zip(exact1["beta_exact_float"], res1.coefficients):
            self.assertLess(abs(b_exact - b_svd), 1e-10)

        # Kiểm chứng chéo 3 lớp (trực giao, LOOCV ma trận Hat vs fit lại n lần, ANOVA)
        v1 = CrossVerifier.verify_regression_fit(res1)
        self.assertTrue(v1["passed"], msg=f"Verify linear failed: {v1['errors']}")
        self.assertLess(v1["normal_eq_inf_norm"], 1e-8)
        self.assertLess(v1["loocv_max_diff"], 1e-8)
        self.assertLess(v1["anova_diff"], 1e-10)

        # Kiểm tra JSON serializable
        payload = json.dumps(res1.to_dict(), ensure_ascii=False)
        self.assertIn("apa_jars_summary", payload)

        # Dữ liệu bậc 2: y = 1.5 - 2x + 0.5x^2 + nhiễu nhỏ
        x_quad = [-3, -2, -1, 0, 1, 2, 3, 4, 5]
        y_quad = [12.1, 7.4, 4.0, 1.5, 0.1, -0.4, 0.0, 1.6, 4.1]
        res2 = fit_regression(x_quad, y_quad, degree=2)
        self.assertEqual(res2.p, 3)
        self.assertTrue(res2.exact_latex_steps["is_exact"])
        for b_exact, b_svd in zip(res2.exact_latex_steps["beta_exact_float"], res2.coefficients):
            self.assertLess(abs(b_exact - b_svd), 1e-10)
        self.assertAlmostEqual(res2.sst, res2.ssr + res2.sse, places=10)

        v2 = CrossVerifier.verify_regression_fit(res2)
        self.assertTrue(v2["passed"], msg=f"Verify quadratic failed: {v2['errors']}")
        self.assertLess(v2["loocv_max_diff"], 1e-8)

    def test_extreme_outlier_triggers_huber_and_ransac_fallback(self) -> None:
        """Dữ liệu có ngoại lai cực đoan phải bị Cook's D bắt và Huber cho sai số sạch thấp hơn OLS."""
        rng = np.random.default_rng(123)
        x = np.linspace(1.0, 15.0, 15)
        y_clean = 3.0 + 2.0 * x + rng.normal(0.0, 0.15, size=len(x))
        y_corrupted = y_clean.copy()
        outlier_idx = 13
        y_corrupted[outlier_idx] += 45.0

        res = fit_regression(x, y_corrupted, degree=1, enable_fallback=True)
        self.assertIn(outlier_idx, res.diagnostics["outlier_indices"])
        self.assertGreater(res.diagnostics["max_cooks_d"], 4.0 / res.n)
        self.assertTrue(any("ngoại lai" in w.lower() for w in res.warnings))

        # Kiểm tra Huber tự kích hoạt và dự báo trên các điểm sạch chính xác hơn OLS
        self.assertIn("huber", res.fallback_models)
        huber = res.fallback_models["huber"]
        self.assertTrue(huber["available"])

        clean_mask = np.ones(len(x), dtype=bool)
        clean_mask[outlier_idx] = False

        b0_ols, b1_ols = res.coefficients
        ols_clean_rmse = float(
            np.sqrt(np.mean((y_clean[clean_mask] - (b0_ols + b1_ols * x[clean_mask])) ** 2))
        )

        b0_hub, b1_hub = huber["coefficients"]
        huber_clean_rmse = float(
            np.sqrt(np.mean((y_clean[clean_mask] - (b0_hub + b1_hub * x[clean_mask])) ** 2))
        )
        self.assertLess(huber_clean_rmse, ols_clean_rmse)

        # Kiểm tra RANSAC chạy an toàn và có trong fallback_models
        self.assertIn("ransac", res.fallback_models)
        self.assertTrue(res.fallback_models["ransac"]["available"])

    def test_multicollinearity_triggers_ridge_fallback(self) -> None:
        """Dữ liệu đa cộng tuyến cao (x2 = 2*x1 + eps) phải cho max_vif > 10 và kích hoạt RidgeCV."""
        rng = np.random.default_rng(42)
        n = 25
        x1 = np.linspace(1.0, 25.0, n)
        x2 = 2.0 * x1 + rng.normal(0.0, 1e-3, size=n)
        X_multi = np.column_stack([x1, x2])
        y = 4.0 + 1.5 * x1 + 0.5 * x2 + rng.normal(0.0, 0.3, size=n)

        res = fit_regression(X_multi, y, degree=1, feature_names=["x_1", "x_2"], enable_fallback=True)
        self.assertGreater(res.diagnostics["max_vif"], 10.0)
        self.assertIn("ridge", res.fallback_models)
        ridge = res.fallback_models["ridge"]
        self.assertTrue(ridge["available"])
        self.assertGreater(ridge["alpha"], 0.0)
        self.assertEqual(len(ridge["coefficients"]), 3)
        self.assertTrue(any("đa cộng tuyến" in w.lower() for w in res.warnings))

        v = CrossVerifier.verify_regression_fit(res)
        self.assertTrue(v["passed"], msg=f"Multivariate verify failed: {v['errors']}")

    def test_predict_extrapolation_and_pi_wider_than_ci(self) -> None:
        """Kiểm tra predict() phát hiện đúng ngoại suy ngoài miền và biên PI luôn rộng hơn CI."""
        x = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]
        y = [2.4, 3.8, 6.3, 7.9, 10.5, 11.7, 14.4, 15.6, 18.3, 19.7]
        res = fit_regression(x, y, degree=1)

        # Điểm nội suy gần tâm miền quan sát
        p_in = res.predict(5.5)
        self.assertFalse(p_in["is_extrapolation"])
        self.assertGreater(p_in["pi_high"] - p_in["pi_low"], p_in["ci_high"] - p_in["ci_low"])
        self.assertLess(p_in["pi_low"], p_in["ci_low"])
        self.assertGreater(p_in["pi_high"], p_in["ci_high"])

        # Điểm ngoại suy xa miền [1, 10]
        p_out = res.predict(20.0)
        self.assertTrue(p_out["is_extrapolation"])
        self.assertGreater(p_out["pi_high"] - p_out["pi_low"], p_out["ci_high"] - p_out["ci_low"])

        # Dự báo hàng loạt
        p_batch = res.predict([5.0, 20.0])
        self.assertEqual(p_batch["is_extrapolation"], [False, True])
        self.assertEqual(len(p_batch["y_hat"]), 2)

    def test_compare_models_and_plot_diagnostics_png(self) -> None:
        """Kiểm tra compare_regression_models chọn đúng bậc 2, cảnh báo quá khớp và vẽ ảnh PNG hợp lệ."""
        rng = np.random.default_rng(42)
        x = np.linspace(-4.0, 4.0, 20)
        y = 1.0 + 0.5 * x - 1.2 * (x ** 2) + rng.normal(0.0, 0.2, size=len(x))

        cmp_res = compare_regression_models(x, y, degrees=(1, 2, 3, 4))
        self.assertEqual(cmp_res["best_degree_by_loocv"], 2)
        self.assertEqual(cmp_res["best_degree_by_bic"], 2)
        self.assertEqual(len(cmp_res["comparison_table"]), 4)
        for key in ("degree", "sse", "r2", "adj_r2", "aic", "bic", "loocv_rmse", "q2", "kfold_rmse_mean"):
            self.assertIn(key, cmp_res["comparison_table"][0])

        # Kiểm tra cảnh báo quá khớp khi thử bậc rất cao trên mẫu nhỏ
        x_small = np.linspace(0.0, 5.0, 9)
        y_small = 2.0 + 3.0 * x_small + rng.normal(0.0, 0.4, size=len(x_small))
        cmp_overfit = compare_regression_models(x_small, y_small, degrees=(1, 2, 6, 8))
        self.assertGreater(len(cmp_overfit["overfitting_warnings"]), 0)

        # Kiểm tra vẽ đồ thị chẩn đoán ra PNG thật (cả dữ liệu có ngoại lai Huber lẫn hồi quy đa biến)
        y_out = y.copy()
        y_out[-1] += 35.0
        res_out = fit_regression(x, y_out, degree=2, enable_fallback=True)

        with tempfile.TemporaryDirectory() as tmpdir:
            png_path = os.path.join(tmpdir, "diag_plot.png")
            returned = plot_regression_diagnostics(
                res_out,
                png_path,
                dpi=300,
                xlabel="Biến độc lập $x$",
                ylabel="Biến phụ thuộc $y$",
            )
            self.assertTrue(os.path.isfile(returned))
            self.assertGreater(os.path.getsize(returned), 10_000)
            with open(returned, "rb") as fh:
                self.assertEqual(fh.read(8), b"\x89PNG\r\n\x1a\n")

            # Kiểm tra n > 30 chuyển sang phương trình thập phân an toàn và vẽ được cho mô hình đa biến
            x_big = np.column_stack([np.linspace(1, 35, 35), np.sin(np.linspace(1, 35, 35))])
            y_big = 2.0 + 1.5 * x_big[:, 0] - 0.8 * x_big[:, 1] + rng.normal(0.0, 0.2, size=35)
            res_big = fit_regression(x_big, y_big, degree=1, feature_names=["t", "s"])
            self.assertFalse(res_big.exact_latex_steps["is_exact"])
            self.assertIn(r"\hat{y} =", res_big.exact_latex_steps["equation_latex"])
            png_multi = os.path.join(tmpdir, "diag_multi.png")
            returned_multi = plot_regression_diagnostics(res_big, png_multi, dpi=150)
            self.assertTrue(os.path.isfile(returned_multi))
            self.assertGreater(os.path.getsize(returned_multi), 8_000)

    def test_plot_outlier_labels_stay_inside_axes_bounds(self) -> None:
        """Nhãn ngoại lai ở mép phải/trái/trên/dưới khung Residuals không được cắt viền hay tràn khung."""
        import matplotlib.figure

        x = list(range(2, 16))
        y = [4.3, 4.8, 5.2, 5.7, 6.1, 6.5, 7.0, 7.3, 7.8, 8.1, 8.5, 8.9, 9.2, 9.6]
        res = fit_regression(x, y, degree=1, enable_fallback=True)
        self.assertIn(13, res.diagnostics["outlier_indices"])

        captured_checks: list[tuple[str, bool]] = []
        orig_savefig = matplotlib.figure.Figure.savefig

        def _spy_savefig(fig_self, *args, **kwargs):
            fig_self.canvas.draw()
            renderer = fig_self.canvas.get_renderer()
            ax_res = fig_self.axes[1]
            ax_box = ax_res.get_window_extent(renderer)
            for txt in ax_res.texts:
                tb = txt.get_window_extent(renderer)
                inside = (
                    tb.x0 >= ax_box.x0 - 1.0
                    and tb.x1 <= ax_box.x1 + 1.0
                    and tb.y0 >= ax_box.y0 - 1.0
                    and tb.y1 <= ax_box.y1 + 1.0
                )
                captured_checks.append((txt.get_text(), inside))
            return orig_savefig(fig_self, *args, **kwargs)

        with tempfile.TemporaryDirectory() as tmpdir:
            out_png = os.path.join(tmpdir, "edge_outlier.png")
            with mock.patch.object(matplotlib.figure.Figure, "savefig", _spy_savefig):
                plot_regression_diagnostics(res, out_png, dpi=150)
            self.assertTrue(os.path.isfile(out_png))
        self.assertGreater(len(captured_checks), 0)
        for label_txt, is_inside in captured_checks:
            self.assertTrue(is_inside, msg=f"Nhãn ngoại lai {label_txt!r} bị tràn khỏi khung Residuals!")

    def test_saturated_sample_safe_loocv_none_and_strict_json(self) -> None:
        """Mẫu bão hòa (n=3, degree=2) phải đặt LOOCV=None, có cảnh báo và xuất JSON allow_nan=False."""
        x = [1.0, 2.0, 3.0]
        y = [2.0, 5.0, 10.0]
        res = fit_regression(x, y, degree=2, enable_fallback=True)

        self.assertEqual(res.df_resid, 0)
        self.assertIsNone(res.cv_metrics["loocv_rmse"])
        self.assertIsNone(res.cv_metrics["loocv_mae"])
        self.assertIsNone(res.cv_metrics["q2"])
        self.assertIsNone(res.cv_metrics["press"])
        self.assertIsNone(res.cv_metrics["kfold_rmse_mean"])
        self.assertTrue(any("bão hòa" in w.lower() for w in res.warnings))

        # Xuất JSON nghiêm ngặt allow_nan=False phải thành công 100%
        dumped = json.dumps(res.to_dict(), allow_nan=False, ensure_ascii=False)
        parsed = json.loads(dumped)
        self.assertIsNone(parsed["cv_metrics"]["loocv_rmse"])

        # Dự báo và vẽ biểu đồ trên mẫu bão hòa vẫn chạy an toàn không crash
        pred = res.predict(2.5)
        self.assertAlmostEqual(pred["y_hat"], 7.25, places=6)
        self.assertIsNone(pred["ci_low"])
        self.assertIsNone(pred["pi_high"])
        json.dumps(pred, allow_nan=False)

        with tempfile.TemporaryDirectory() as tmpdir:
            png_path = os.path.join(tmpdir, "saturated.png")
            out_png = plot_regression_diagnostics(res, png_path, dpi=120)
            self.assertTrue(os.path.isfile(out_png))
            self.assertGreater(os.path.getsize(out_png), 5_000)

    def test_noiseless_large_scale_and_collinear_no_false_outlier_fallback(self) -> None:
        """Dữ liệu khớp tuyệt đối ở thang đo 1e7 và đa cộng tuyến sạch không được báo giả Huber/RANSAC."""
        # Trường hợp 1: Tuyến tính không nhiễu ở thang đo 1e7
        x_big = np.linspace(1e7, 2e7, 12)
        y_big = 2.5 * x_big - 1.0e6
        res_big = fit_regression(x_big, y_big, degree=1, enable_fallback=True)

        self.assertEqual(res_big.diagnostics["outlier_indices"], [])
        self.assertTrue(all(v == 0.0 for v in res_big.diagnostics["studentized_residuals"]))
        self.assertTrue(all(v == 0.0 for v in res_big.diagnostics["cooks_distance"]))
        self.assertNotIn("huber", res_big.fallback_models)
        self.assertNotIn("ransac", res_big.fallback_models)
        json.dumps(res_big.to_dict(), allow_nan=False)

        # Trường hợp 2: Đa cộng tuyến không nhiễu thang đo lớn -> vẫn kích hoạt Ridge, KHÔNG kích hoạt Huber/RANSAC
        x1 = np.linspace(1e7, 1e7 + 14.0, 15)
        x2 = 2.0 * x1 + np.linspace(0.0, 1e-4, 15)
        X_col = np.column_stack([x1, x2])
        y_col = 3.0 * x1 + 5.0
        res_col = fit_regression(X_col, y_col, degree=1, feature_names=["x_1", "x_2"], enable_fallback=True)

        self.assertEqual(res_col.diagnostics["outlier_indices"], [])
        self.assertNotIn("huber", res_col.fallback_models)
        self.assertNotIn("ransac", res_col.fallback_models)
        self.assertIn("ridge", res_col.fallback_models)
        self.assertTrue(res_col.fallback_models["ridge"]["available"])
        json.dumps(res_col.to_dict(), allow_nan=False)

    def test_extreme_leverage_masking_triggers_robust_fallback_and_refit_loocv(self) -> None:
        """Điểm đòn bẩy cực đoan (h_ii -> 1) che khuất phần dư phải bị bắt và kích hoạt Huber/RANSAC."""
        x = [0.0, 0.0, 0.0, 0.0, 100.0]
        y = [1.0, 1.1, 0.9, 1.0, 500.0]
        res = fit_regression(x, y, degree=1, enable_fallback=True)

        self.assertIn(4, res.diagnostics["high_leverage_indices"])
        self.assertTrue(any("đòn bẩy cực đoan" in w.lower() for w in res.warnings))
        self.assertIn("huber", res.fallback_models)
        self.assertTrue(res.fallback_models["huber"]["available"])
        self.assertIn("ransac", res.fallback_models)
        self.assertTrue(res.fallback_models["ransac"]["available"])

        # n - 1 = 4 > p = 2 dù h_44 = 1 -> phải chuyển sang fit rời từng điểm cho LOOCV hữu hạn
        self.assertEqual(res.cv_metrics["loocv_method"], "leave_one_out_refit")
        self.assertIsNotNone(res.cv_metrics["loocv_rmse"])
        self.assertTrue(np.isfinite(res.cv_metrics["loocv_rmse"]))
        json.dumps(res.to_dict(), allow_nan=False)

    def test_nan_policy_omit_and_raise_in_fit_regression(self) -> None:
        """Kiểm tra nan_policy='raise' giữ tương thích ngược và nan_policy='omit' lọc dòng NaN/Inf an toàn."""
        x_dirty = [1.0, 2.0, float("nan"), 4.0, 5.0, float("inf"), 7.0, 8.0]
        y_dirty = [3.1, 5.0, 7.0, float("nan"), 11.1, 13.0, 15.0, 17.1]

        # Mặc định nan_policy='raise' phải báo lỗi ValueError
        with self.assertRaises(ValueError):
            fit_regression(x_dirty, y_dirty, degree=1)

        # Giá trị nan_policy không hợp lệ phải báo lỗi ValueError
        with self.assertRaises(ValueError):
            fit_regression(x_dirty, y_dirty, degree=1, nan_policy="ignore")

        # Chế độ nan_policy='omit' lọc bỏ đúng 3 dòng bẩn (chỉ số 2, 3, 5), giữ lại 5 dòng sạch
        res = fit_regression(x_dirty, y_dirty, degree=1, nan_policy="omit")
        self.assertEqual(res.n, 5)
        self.assertEqual(res.diagnostics["n_dropped_nonfinite"], 3)
        self.assertTrue(any("nan_policy='omit'" in w for w in res.warnings))
        self.assertAlmostEqual(res.coefficients[1], 2.0, delta=0.05)
        json.dumps(res.to_dict(), allow_nan=False)

        # Kiểm tra thêm dữ liệu 2D có dòng chứa -inf
        X_2d = np.array([[1.0, 2.0], [2.0, 1.0], [3.0, -np.inf], [4.0, 3.0], [5.0, 6.0], [6.0, 5.0]])
        y_2d = np.array([5.0, 4.0, 11.0, 10.0, 17.0, 16.0])
        res_2d = fit_regression(X_2d, y_2d, degree=1, nan_policy="omit")
        self.assertEqual(res_2d.n, 5)
        self.assertEqual(res_2d.diagnostics["n_dropped_nonfinite"], 1)

    def test_nan_policy_omit_and_raise_in_compare_regression_models(self) -> None:
        """compare_regression_models hỗ trợ nan_policy='omit' và vẫn báo lỗi mặc định ở 'raise'."""
        rng = np.random.default_rng(101)
        x = np.linspace(-3.0, 3.0, 16)
        y = 1.0 - 0.5 * x + 1.5 * (x ** 2) + rng.normal(0.0, 0.15, size=len(x))
        x_dirty = x.copy()
        y_dirty = y.copy()
        x_dirty[2] = np.nan
        y_dirty[9] = np.inf

        with self.assertRaises(ValueError):
            compare_regression_models(x_dirty, y_dirty, degrees=(1, 2, 3))

        cmp_res = compare_regression_models(x_dirty, y_dirty, degrees=(1, 2, 3), nan_policy="omit")
        self.assertEqual(cmp_res["n_dropped_nonfinite"], 2)
        self.assertEqual(cmp_res["best_degree_by_loocv"], 2)
        self.assertEqual(cmp_res["best_degree_by_bic"], 2)
        self.assertEqual(cmp_res["models"][2].n, 14)
        self.assertTrue(any("nan_policy='omit'" in w for w in cmp_res["overfitting_warnings"]))

    def test_to_dict_recursive_json_finite_across_edge_regimes(self) -> None:
        """Mọi chế độ biên (khớp tuyệt đối f_stat=inf, bão hòa, đòn bẩy cao, NaN omit) đều JSON-finite."""
        regimes = [
            fit_regression([1, 2, 3, 4, 5], [2, 4, 6, 8, 10], degree=1),
            fit_regression([1, 2, 3], [1, 4, 9], degree=2),
            fit_regression([0, 0, 0, 0, 100], [1, 1.1, 0.9, 1, 500], degree=1),
            fit_regression([1, float("nan"), 2, 3, 4, 5], [2.1, 4.0, 3.9, 6.2, 8.1, 10.0], nan_policy="omit"),
        ]
        for res in regimes:
            serialized = json.dumps(res.to_dict(), allow_nan=False, ensure_ascii=False)
            self.assertIsInstance(json.loads(serialized), dict)


class TestResilienceAndCrossVerifier(unittest.TestCase):
    """Kiểm thử cơ chế thử lại, thao tác nguyên tử DOCX, Word COM và CrossVerifier."""

    def test_retry_with_backoff_succeeds_on_third_attempt(self) -> None:
        """Hàm lỗi 2 lần rồi thành công ở lần thứ 3 phải trả kết quả đúng kèm telemetry."""
        state = {"calls": 0}
        retry_events: list[tuple[int, str, float]] = []

        @retry_with_backoff(
            max_attempts=3,
            base_delay=0.01,
            max_delay=0.05,
            jitter=0.1,
            retry_exceptions=(RuntimeError,),
            on_retry=lambda att, exc, dly: retry_events.append((att, str(exc), dly)),
        )
        def flaky_task(value: int) -> int:
            state["calls"] += 1
            if state["calls"] < 3:
                raise RuntimeError(f"Lỗi tạm thời lần {state['calls']}")
            return value * 10

        out = flaky_task(4)
        self.assertEqual(out, 40)
        self.assertEqual(state["calls"], 3)
        self.assertEqual(len(retry_events), 2)
        self.assertEqual(flaky_task.last_telemetry["attempts"], 3)
        self.assertTrue(flaky_task.last_telemetry["succeeded"])

        # Kiểm tra run_with_retry khi luôn lỗi -> ném ngoại lệ sau đủ số lần thử
        fail_count = {"n": 0}

        def always_fail() -> None:
            fail_count["n"] += 1
            raise ValueError("Thất bại cố định")

        with self.assertRaises(ValueError):
            run_with_retry(always_fail, max_attempts=2, base_delay=0.005, jitter=0.0)
        self.assertEqual(fail_count["n"], 2)

    def test_atomic_docx_operation_rollback_and_permission_fallback(self) -> None:
        """Kiểm tra rollback khi có ngoại lệ giữa chừng và tạo _Updated.docx khi gặp PermissionError."""
        with tempfile.TemporaryDirectory() as tmpdir:
            target = os.path.join(tmpdir, "report.docx")
            orig_bytes = b"ORIGINAL_DOCX_SNAPSHOT_BYTES"
            with open(target, "wb") as fh:
                fh.write(orig_bytes)

            # 1. Rollback khi gặp ngoại lệ giữa chừng (kể cả khi tệp gốc bị ghi đè trực tiếp)
            op_fail = atomic_docx_operation(target)
            with self.assertRaises(RuntimeError):
                with op_fail as work_path:
                    with open(work_path, "wb") as fh:
                        fh.write(b"CORRUPTED_STAGE_BYTES")
                    with open(target, "wb") as fh:
                        fh.write(b"CORRUPTED_DIRECT_BYTES")
                    raise RuntimeError("Giả lập lỗi giữa chừng")

            self.assertTrue(op_fail.rolled_back)
            with open(target, "rb") as fh:
                self.assertEqual(fh.read(), orig_bytes)

            # 2. Fallback sang report_Updated.docx khi đích bị khóa (PermissionError)
            new_bytes = b"NEW_SAFE_DOCX_CONTENT"
            op_lock = atomic_docx_operation(target, fallback_suffix="_Updated")
            with mock.patch("os.replace", side_effect=PermissionError("Tệp đang mở trong Word")):
                with op_lock as work_path:
                    with open(work_path, "wb") as fh:
                        fh.write(new_bytes)

            expected_fallback = os.path.join(tmpdir, "report_Updated.docx")
            self.assertTrue(op_lock.fallback_used)
            self.assertEqual(op_lock.final_path, expected_fallback)
            self.assertEqual(work_path.final_path, expected_fallback)
            self.assertTrue(os.path.isfile(expected_fallback))
            with open(expected_fallback, "rb") as fh:
                self.assertEqual(fh.read(), new_bytes)
            # Tệp gốc không bị phá hỏng
            with open(target, "rb") as fh:
                self.assertEqual(fh.read(), orig_bytes)

    def test_safe_word_com_call_retry_lock_cleanup_and_timeout(self) -> None:
        """Kiểm tra bọc Word COM thử lại khi gặp RPC_E_CALL_REJECTED, dọn ~$* và bắt TimeoutError."""
        with tempfile.TemporaryDirectory() as tmpdir:
            stale_lock = os.path.join(tmpdir, "~$draft_report.docx")
            with open(stale_lock, "wb") as fh:
                fh.write(b"lock")

            calls = {"n": 0}

            def flaky_com() -> str:
                calls["n"] += 1
                if calls["n"] == 1:
                    raise RuntimeError(RPC_E_CALL_REJECTED, "Call was rejected by callee")
                return "COM_OK"

            res = safe_word_com_call(flaky_com, timeout_seconds=10, max_attempts=2, cleanup_dir=tmpdir)
            self.assertEqual(res, "COM_OK")
            self.assertEqual(calls["n"], 2)
            self.assertFalse(os.path.exists(stale_lock))

            # Kiểm tra timeout an toàn
            with self.assertRaises(TimeoutError):
                safe_word_com_call(lambda: time.sleep(0.5), timeout_seconds=0.08, max_attempts=1)

    def test_cross_verifier_linear_system_and_matrix_decomposition(self) -> None:
        """Kiểm tra verify_linear_system và verify_matrix_decomposition với trường hợp đúng và sai."""
        A = np.array([[3.0, 2.0, -1.0], [2.0, -2.0, 4.0], [-1.0, 0.5, -1.0]])
        b = np.array([1.0, -2.0, 0.0])
        x = np.linalg.solve(A, b)

        ok_lin = CrossVerifier.verify_linear_system(A, b, x, tol=1e-8)
        self.assertTrue(ok_lin["passed"])
        self.assertTrue(ok_lin["is_consistent"])
        self.assertTrue(ok_lin["has_unique_solution"])
        self.assertLess(ok_lin["residual_inf_norm"], 1e-12)

        bad_lin = CrossVerifier.verify_linear_system(A, b, x + 0.1, tol=1e-8)
        self.assertFalse(bad_lin["passed"])

        # Hệ vô nghiệm: rank(A) < rank([A|b])
        A_inc = np.array([[1.0, 1.0], [2.0, 2.0]])
        b_inc = np.array([1.0, 5.0])
        inc_check = CrossVerifier.verify_linear_system(A_inc, b_inc, np.array([0.0, 1.0]))
        self.assertFalse(inc_check["passed"])
        self.assertFalse(inc_check["is_consistent"])

        # Chéo hóa ma trận đối xứng A = P D P^{-1}
        A_sym = np.array([[4.0, 1.0], [1.0, 4.0]])
        eigvals, P = np.linalg.eigh(A_sym)
        D = np.diag(eigvals)

        ok_dec = CrossVerifier.verify_matrix_decomposition(A_sym, P, D, tol=1e-8)
        self.assertTrue(ok_dec["passed"])
        self.assertTrue(ok_dec["is_invertible"])
        self.assertTrue(ok_dec["is_diagonal"])
        self.assertLess(ok_dec["residual_inf_norm"], 1e-12)

        # Ma trận P suy biến phải bị từ chối
        P_sing = np.array([[1.0, 1.0], [1.0, 1.0]])
        bad_dec = CrossVerifier.verify_matrix_decomposition(A_sym, P_sing, D, tol=1e-8)
        self.assertFalse(bad_dec["passed"])
        self.assertFalse(bad_dec["is_invertible"])

    def test_cross_verifier_docx_vs_pdf(self) -> None:
        """Kiểm tra đối chiếu chéo DOCX ↔ PDF (Heading 1, Caption động, /Author, BAD_TOKENS, font CJK)."""
        with tempfile.TemporaryDirectory() as tmpdir:
            docx_path = os.path.join(tmpdir, "sample.docx")
            pdf_ok_path = os.path.join(tmpdir, "sample_ok.pdf")
            pdf_bad_path = os.path.join(tmpdir, "sample_bad.pdf")

            # Tạo DOCX hợp lệ có Author, Heading 1 và 1 Caption động dùng SEQ
            doc = docx.Document()
            doc.core_properties.author = "Nhom Nghien Cuu 01"
            doc.add_heading("CHUONG 1. TONG QUAN", level=1)
            doc.add_paragraph("Noi dung mo dau bao cao.")
            add_caption(doc, "Table", "Ket qua hoi quy mau")
            doc.save(docx_path)

            # Tạo PDF khớp 100% qua PyMuPDF (dùng nhãn Table ASCII tương thích Base-14 Helvetica)
            pdf_doc = fitz.open()
            pdf_doc.set_metadata({"author": "Nhom Nghien Cuu 01", "title": "Bao cao mau"})
            page = pdf_doc.new_page()
            page.insert_text((72, 80), "CHUONG 1. TONG QUAN", fontsize=14, fontname="helv")
            page.insert_text((72, 110), "Noi dung mo dau bao cao.", fontsize=11, fontname="helv")
            page.insert_text((72, 140), "Table 1.1: Ket qua hoi quy mau", fontsize=11, fontname="helv")
            pdf_doc.save(pdf_ok_path)
            pdf_doc.close()

            v_ok = CrossVerifier.verify_docx_vs_pdf(docx_path, pdf_ok_path)
            self.assertTrue(v_ok["passed"], msg=f"DOCX vs PDF verify failed: {v_ok['errors']}")
            self.assertEqual(v_ok["page_count"], 1)
            self.assertTrue(v_ok["author_match"])
            self.assertEqual(v_ok["docx_dynamic_captions"], 1)
            self.assertEqual(v_ok["pdf_rendered_captions"], 1)
            self.assertEqual(v_ok["bad_token_hits"], [])
            self.assertEqual(v_ok["cjk_font_hits"], [])

            # Tạo PDF lỗi (sai /Author, chứa Error!, thiếu Caption)
            pdf_bad = fitz.open()
            pdf_bad.set_metadata({"author": "Tac Gia Khac"})
            page_bad = pdf_bad.new_page()
            page_bad.insert_text((72, 80), "Error! Bookmark not defined", fontsize=12, fontname="helv")
            pdf_bad.save(pdf_bad_path)
            pdf_bad.close()

            v_bad = CrossVerifier.verify_docx_vs_pdf(docx_path, pdf_bad_path)
            self.assertFalse(v_bad["passed"])
            self.assertFalse(v_bad["author_match"])
            self.assertGreater(len(v_bad["bad_token_hits"]), 0)
            self.assertGreater(len(v_bad["missing_headings"]), 0)

    def test_cross_verifier_caption_regex_prose_and_wrapped_tof(self) -> None:
        """Regex caption không quay lui vào câu văn/bảng và bỏ qua mục TOF gãy 2-3 dòng."""
        # 1. Xác minh regex không khớp nhầm tham chiếu trong văn xuôi hay ô bảng
        non_captions = [
            "Hình 1.1 mô tả cấu trúc mạng mẫu.",
            "Bảng 1.2 tổng hợp sai số của hai mô hình.",
            "Hình 1.2(a)",
            "Hình 1.2(b)",
            "Figure 1.1 shows the experiment workflow.",
            "Figure 1.2(a)",
            "Table 1.2 puts both estimates side by side.",
            "Figure 12.1 illustrates the residual trend.",
        ]
        for line in non_captions:
            self.assertIsNone(
                resilience._PDF_CAPTION_LINE_RE.match(line),
                msg=f"Khớp nhầm câu văn/ô bảng thành Caption: {line!r}",
            )

        valid_captions = [
            "Hình 1.1: Biểu đồ phân phối dữ liệu mẫu.",
            "Bảng 1.2: Tổng hợp chỉ số kiểm định.",
            "Figure 1.1: Synthetic workflow overview.",
            "Table 1.2. Summary of regression estimates.",
            "Table 2: Direct sequence caption.",
        ]
        for line in valid_captions:
            self.assertIsNotNone(
                resilience._PDF_CAPTION_LINE_RE.match(line),
                msg=f"Bỏ sót Caption hợp lệ: {line!r}",
            )

        # 2. Kiểm tra end-to-end DOCX <-> PDF với trang LIST OF FIGURES gãy 2 dòng,
        #    trang TOF nối tiếp không tiêu đề và các câu văn tham chiếu Figure/Table
        with tempfile.TemporaryDirectory() as tmpdir:
            docx_path = os.path.join(tmpdir, "wrapped_tof.docx")
            pdf_path = os.path.join(tmpdir, "wrapped_tof.pdf")

            doc = docx.Document()
            doc.core_properties.author = "Research Group Alpha"
            doc.add_heading("LIST OF FIGURES", level=1)
            doc._body._body.append(make_tof_field_para("Figure"))
            doc.add_heading("CHAPTER 1. EXPERIMENTAL RESULTS", level=1)
            doc.add_paragraph("Figure 1.1 shows the baseline architecture in prose.")
            add_caption(doc, "Figure", "Baseline architecture diagram.")
            doc.add_paragraph("Table 1.1 puts all evaluation metrics side by side.")
            add_caption(doc, "Table", "Summary of quantitative metrics.")
            doc.save(docx_path)

            pdf_doc = fitz.open()
            pdf_doc.set_metadata({"author": "Research Group Alpha", "title": "Synthetic Report"})

            # Trang 1: LIST OF FIGURES chứa cả mục 1 dòng lẫn mục gãy 2 dòng không có dấu chấm ở dòng 1
            p1 = pdf_doc.new_page()
            p1.insert_text((72, 70), "LIST OF FIGURES", fontsize=14, fontname="helv")
            p1.insert_text((72, 100), "Figure 1.1: Baseline architecture diagram. ......................... 3", fontsize=10, fontname="helv")
            p1.insert_text((72, 120), "Figure 1.2: Extended diagnostic curves across multiple", fontsize=10, fontname="helv")
            p1.insert_text((72, 136), "validation splits. ......................................................... 4", fontsize=10, fontname="helv")

            # Trang 2: Trang nối tiếp TOF không có tiêu đề (kiểm tra lookahead 2-3 dòng độc lập)
            p2 = pdf_doc.new_page()
            p2.insert_text((72, 80), "Table 1.1: Summary of quantitative metrics across", fontsize=10, fontname="helv")
            p2.insert_text((72, 96), "synthetic benchmark regimes.", fontsize=10, fontname="helv")
            p2.insert_text((72, 112), "continued details. ........................................................ 5", fontsize=10, fontname="helv")

            # Trang 3: Thân bài có câu văn tham chiếu + đúng 2 Caption thật
            p3 = pdf_doc.new_page()
            p3.insert_text((72, 70), "CHAPTER 1. EXPERIMENTAL RESULTS", fontsize=14, fontname="helv")
            p3.insert_text((72, 100), "Figure 1.1 shows the baseline architecture in prose.", fontsize=11, fontname="helv")
            p3.insert_text((72, 120), "Figure 1.2(a)", fontsize=11, fontname="helv")
            p3.insert_text((72, 145), "Figure 1.1: Baseline architecture diagram.", fontsize=11, fontname="helv")
            p3.insert_text((72, 175), "Table 1.1 puts all evaluation metrics side by side.", fontsize=11, fontname="helv")
            p3.insert_text((72, 195), "Table 1.1: Summary of quantitative metrics.", fontsize=11, fontname="helv")

            pdf_doc.save(pdf_path)
            pdf_doc.close()

            rep = CrossVerifier.verify_docx_vs_pdf(docx_path, pdf_path)
            self.assertTrue(rep["passed"], msg=f"Wrapped TOF verify failed: {rep['errors']}")
            self.assertTrue(rep["caption_match"])
            self.assertEqual(rep["docx_dynamic_captions"], 2)
            self.assertEqual(rep["pdf_rendered_captions"], 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
