"""
Động cơ Hồi quy Tuyến tính & Đa thức, Chẩn đoán Thống kê, Kiểm định Chéo và Dự phòng Tự động.

Thiết kế:
- Giải bài toán bình phương tối thiểu (OLS) bằng scipy.linalg.lstsq (phân rã SVD ổn định số học),
  hỗ trợ cả hồi quy đơn/đa thức bậc d (x 1 chiều) và hồi quy đa biến (X 2 chiều).
- Khi kích thước nhỏ (n <= 30, p <= 5), tự động tính nghiệm giải tích chính xác bằng fractions.Fraction
  (khử Gauss-Jordan có chọn phần tử trụ) để xuất chuỗi LaTeX sạch tương thích latex_omml.py.
- Tự động tính đủ bộ chẩn đoán thống kê (Shapiro-Wilk, Durbin-Watson, Breusch-Pagan, đòn bẩy Hat,
  phần dư chuẩn hóa ngoài studentized, khoảng cách Cook, VIF, chỉ số điều kiện) và kiểm định chéo
  (LOOCV công thức đóng qua ma trận Hat + K-Fold CV).
- Tự động kích hoạt mô hình dự phòng (Huber / RANSAC khi có ngoại lai; RidgeCV khi đa cộng tuyến)
  kèm cảnh báo tiếng Việt dễ diễn giải trong báo cáo học thuật.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from fractions import Fraction
import math
import os
import re
from typing import Any

import numpy as np
from scipy import linalg, stats
from sklearn.linear_model import HuberRegressor, RANSACRegressor, RidgeCV
from sklearn.model_selection import KFold


def _to_fraction(val: Any) -> Fraction:
    """Chuyển đổi giá trị số đầu vào sang phân số chính xác, tránh sai số biểu diễn nhị phân float."""
    if isinstance(val, Fraction):
        return val
    if isinstance(val, (int, np.integer)):
        return Fraction(int(val))
    fval = float(val)
    if abs(fval) < 1e-15:
        return Fraction(0)
    # Dùng chuỗi thập phân chuẩn thay vì Fraction(float) để 0.1 trở thành 1/10 thay vì mẫu số 2^55
    return Fraction(str(fval))


def _solve_exact_linear_system(A: list[list[Fraction]], b: list[Fraction]) -> list[Fraction] | None:
    """Giải hệ phương trình tuyến tính chính xác trên trường Q bằng khử Gauss-Jordan có chọn trụ."""
    n = len(A)
    aug = [row[:] + [b[i]] for i, row in enumerate(A)]

    for col in range(n):
        pivot_row = max(range(col, n), key=lambda r: abs(aug[r][col]))
        if aug[pivot_row][col] == 0:
            return None
        if pivot_row != col:
            aug[col], aug[pivot_row] = aug[pivot_row], aug[col]

        pivot_val = aug[col][col]
        aug[col] = [val / pivot_val for val in aug[col]]

        for r in range(n):
            if r == col:
                continue
            factor = aug[r][col]
            if factor != 0:
                aug[r] = [aug[r][c] - factor * aug[col][c] for c in range(n + 1)]

    return [aug[i][n] for i in range(n)]


def _fraction_to_latex(val: Fraction, signed: bool = False) -> str:
    """Biến đổi Fraction sang chuỗi LaTeX chuẩn tương thích trình biên dịch OMML."""
    sign = ""
    if val < 0:
        sign = "-"
        val = -val
    elif signed:
        sign = "+"

    if val.denominator == 1:
        return f"{sign}{val.numerator}"
    return f"{sign}\\frac{{{val.numerator}}}{{{val.denominator}}}"


def _matrix_fractions_to_latex(mat: list[list[Fraction]]) -> str:
    """Xuất ma trận Fraction thành môi trường pmatrix sạch."""
    rows_str = [" & ".join(_fraction_to_latex(cell) for cell in row) for row in mat]
    return "\\begin{pmatrix} " + " \\\\ ".join(rows_str) + " \\end{pmatrix}"


def _vector_fractions_to_latex(vec: list[Fraction]) -> str:
    """Xuất vector cột Fraction thành môi trường pmatrix sạch."""
    rows_str = [_fraction_to_latex(cell) for cell in vec]
    return "\\begin{pmatrix} " + " \\\\ ".join(rows_str) + " \\end{pmatrix}"


def _feature_to_latex_symbol(name: str) -> str:
    """Chuẩn hóa tên biến thành ký hiệu toán học hợp lệ cho latex_omml.py."""
    cleaned = name.strip()
    if re.fullmatch(r"[A-Za-z](?:_[A-Za-z0-9]+)?(?:\^\d+)?", cleaned):
        return cleaned
    if re.fullmatch(r"[A-Za-z]_\{\d+\}", cleaned):
        return cleaned
    return f"\\text{{{cleaned}}}"


def _build_equation_latex(
    coefficients: list[Fraction] | list[float],
    feature_names: list[str],
    exact: bool = True,
    decimals: int = 4,
) -> str:
    """Dựng phương trình hồi quy LaTeX dạng \\hat{y} = b_0 + b_1 x + ... chuẩn dấu cộng/trừ."""
    terms: list[str] = []
    for idx, (coef, fname) in enumerate(zip(coefficients, feature_names)):
        if exact:
            assert isinstance(coef, Fraction)
            if coef == 0:
                continue
            is_neg = coef < 0
            abs_str = _fraction_to_latex(-coef if is_neg else coef)
        else:
            fval = float(coef)
            if abs(fval) < 10 ** (-(decimals + 2)):
                continue
            is_neg = fval < 0
            abs_str = f"{abs(fval):.{decimals}f}"

        is_intercept = idx == 0 and fname.lower() in ("intercept", "const", "1")
        if is_intercept:
            term_body = abs_str
        else:
            sym = _feature_to_latex_symbol(fname)
            if exact and abs_str == "1":
                term_body = sym
            else:
                term_body = f"{abs_str} {sym}"

        if not terms:
            terms.append(f"-{term_body}" if is_neg else term_body)
        else:
            op = "-" if is_neg else "+"
            terms.append(f"{op} {term_body}")

    rhs = " ".join(terms) if terms else "0"
    return f"\\hat{{y}} = {rhs}"


def _format_apa_bounded(val: float) -> str:
    """Định dạng số liệu giới hạn trong [-1, 1] theo chuẩn APA 7 (bỏ số 0 đứng trước dấu chấm)."""
    if not math.isfinite(val):
        return "NA"
    if 0.0 <= val < 1.0:
        s = f"{val:.3f}"
        return s[1:] if s.startswith("0.") else s
    if -1.0 < val < 0.0:
        s = f"{abs(val):.3f}"
        return "-" + (s[1:] if s.startswith("0.") else s)
    return f"{val:.3f}"


def _format_apa_p(pval: float) -> str:
    """Định dạng giá trị p theo chuẩn APA 7 JARS."""
    if not math.isfinite(pval):
        return "p = NA"
    if pval < 0.001:
        return "p < .001"
    s = f"{pval:.3f}"
    if s.startswith("0."):
        s = s[1:]
    return f"p = {s}"


def _build_design_matrix(
    x_arr: np.ndarray,
    degree: int,
    n_raw_features: int,
) -> np.ndarray:
    """Xây dựng ma trận thiết kế X có cột hệ số chặn ở vị trí đầu tiên."""
    if n_raw_features == 1:
        x_col = x_arr.reshape(-1)
        cols = [np.ones_like(x_col, dtype=float)]
        for d in range(1, degree + 1):
            cols.append(x_col ** d)
        return np.column_stack(cols)
    ones = np.ones((x_arr.shape[0], 1), dtype=float)
    return np.hstack([ones, x_arr])


def _compute_exact_latex_steps(
    x_orig: Any,
    y_orig: Any,
    degree: int,
    n_raw_features: int,
    feature_names: list[str],
    beta_float: list[float],
) -> dict[str, Any]:
    """Tính nghiệm phân số chính xác qua phương trình chuẩn X^T X beta = X^T y khi n <= 30 và p <= 5."""
    eq_decimal = _build_equation_latex(beta_float, feature_names, exact=False, decimals=4)
    n = len(y_orig)
    p = len(feature_names)

    if n > 30 or p > 5:
        return {
            "is_exact": False,
            "reason": f"Chỉ tính phân số chính xác khi n <= 30 và p <= 5 (hiện tại n={n}, p={p}).",
            "xtx_latex": "",
            "xty_latex": "",
            "beta_latex": "",
            "equation_latex": eq_decimal,
            "equation_decimal_latex": eq_decimal,
        }

    # Dựng ma trận thiết kế X và vector y hoàn toàn bằng Fraction để giữ nguyên tính giải tích
    y_frac = [_to_fraction(v) for v in y_orig]
    X_frac: list[list[Fraction]] = []
    if n_raw_features == 1:
        for xi in x_orig:
            val = _to_fraction(xi[0] if isinstance(xi, (list, tuple, np.ndarray)) else xi)
            row = [Fraction(1)]
            cur = Fraction(1)
            for _ in range(degree):
                cur *= val
                row.append(cur)
            X_frac.append(row)
    else:
        for row_x in x_orig:
            X_frac.append([Fraction(1)] + [_to_fraction(v) for v in row_x])

    # Tính chính xác X^T X và X^T y
    xtx: list[list[Fraction]] = [
        [sum(X_frac[k][i] * X_frac[k][j] for k in range(n)) for j in range(p)]
        for i in range(p)
    ]
    xty: list[Fraction] = [
        sum(X_frac[k][i] * y_frac[k] for k in range(n))
        for i in range(p)
    ]

    beta_exact = _solve_exact_linear_system(xtx, xty)
    if beta_exact is None:
        return {
            "is_exact": False,
            "reason": "Ma trận X^T X suy biến trong số học chính xác nên không thể nghịch đảo trực tiếp.",
            "xtx_latex": f"X^T X = {_matrix_fractions_to_latex(xtx)}",
            "xty_latex": f"X^T y = {_vector_fractions_to_latex(xty)}",
            "beta_latex": "",
            "equation_latex": eq_decimal,
            "equation_decimal_latex": eq_decimal,
        }

    return {
        "is_exact": True,
        "xtx_latex": f"X^T X = {_matrix_fractions_to_latex(xtx)}",
        "xty_latex": f"X^T y = {_vector_fractions_to_latex(xty)}",
        "beta_latex": f"\\hat{{\\beta}} = {_vector_fractions_to_latex(beta_exact)}",
        "equation_latex": _build_equation_latex(beta_exact, feature_names, exact=True),
        "equation_decimal_latex": eq_decimal,
        "beta_exact": [str(b) for b in beta_exact],
        "beta_exact_float": [float(b) for b in beta_exact],
    }


def _compute_vif(X: np.ndarray, feature_names: list[str]) -> tuple[dict[str, float], float]:
    """Tính hệ số phóng đại phương sai (VIF) cho từng biến độc lập không tính hệ số chặn."""
    _, p = X.shape
    if p <= 1:
        return {}, 1.0
    if p == 2:
        # Mô hình đơn biến không có hiện tượng đa cộng tuyến giữa các biến giải thích
        return {feature_names[1]: 1.0}, 1.0

    vif_map: dict[str, float] = {}
    for j in range(1, p):
        y_j = X[:, j]
        other_cols = [c for c in range(p) if c != j]
        X_other = X[:, other_cols]
        coef_j, _, _, _ = linalg.lstsq(X_other, y_j)
        pred_j = X_other @ coef_j
        sse_j = float(np.sum((y_j - pred_j) ** 2))
        sst_j = float(np.sum((y_j - np.mean(y_j)) ** 2))
        if sst_j <= 1e-30:
            vif_val = 1e12
        else:
            r2_j = max(0.0, min(1.0, 1.0 - sse_j / sst_j))
            denom = 1.0 - r2_j
            vif_val = 1e12 if denom <= 1e-12 else float(min(1.0 / denom, 1e12))
        vif_map[feature_names[j]] = vif_val

    max_vif = float(max(vif_map.values())) if vif_map else 1.0
    return vif_map, max_vif


def _compute_breusch_pagan(X: np.ndarray, residuals: np.ndarray) -> tuple[float, float]:
    """Kiểm định Breusch-Pagan (phiên bản studentized Koenker) cho phương sai sai số thay đổi."""
    n, p = X.shape
    e2 = residuals ** 2
    sst_e2 = float(np.sum((e2 - np.mean(e2)) ** 2))
    if sst_e2 <= 1e-30 or p <= 1:
        return 0.0, 1.0
    coef_aux, _, _, _ = linalg.lstsq(X, e2)
    e2_hat = X @ coef_aux
    sse_e2 = float(np.sum((e2 - e2_hat) ** 2))
    r2_aux = max(0.0, min(1.0, 1.0 - sse_e2 / sst_e2))
    lm_stat = float(n * r2_aux)
    p_val = float(stats.chi2.sf(lm_stat, df=p - 1))
    return lm_stat, p_val


def _sanitize_json_value(obj: Any) -> Any:
    """Làm sạch đệ quy mọi giá trị NaN/Inf sang None để json.dumps(..., allow_nan=False) luôn an toàn."""
    if isinstance(obj, (bool, np.bool_)):
        return bool(obj)
    if isinstance(obj, (int, np.integer)):
        return int(obj)
    if isinstance(obj, (float, np.floating)):
        fval = float(obj)
        return fval if math.isfinite(fval) else None
    if isinstance(obj, dict):
        return {str(k): _sanitize_json_value(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_sanitize_json_value(v) for v in obj]
    if isinstance(obj, np.ndarray):
        return _sanitize_json_value(obj.tolist())
    return obj


def _compute_cv_metrics(
    X: np.ndarray,
    y_arr: np.ndarray,
    residuals: np.ndarray,
    leverage: np.ndarray,
    sst: float,
    df_resid: int,
) -> dict[str, Any]:
    """Tính LOOCV (ma trận Hat hoặc fit rời từng điểm khi h_ii gần 1) và K-Fold CV không sinh NaN/Inf."""
    n, p = X.shape

    # 1. LOOCV: ưu tiên công thức đóng ma trận Hat khi đủ bậc tự do và mọi 1 - h_ii > 1e-10;
    #    nếu có điểm đòn bẩy xấp xỉ 1 nhưng n - 1 > p thì chuyển sang fit rời từng điểm.
    one_minus_h = 1.0 - leverage
    press: float | None = None
    loocv_rmse: float | None = None
    loocv_mae: float | None = None
    q2: float | None = None
    loocv_method = "unavailable"

    if df_resid > 0 and np.all(one_minus_h > 1e-10):
        e_loo = residuals / one_minus_h
        if np.all(np.isfinite(e_loo)):
            press_v = float(np.sum(e_loo ** 2))
            rmse_v = float(np.sqrt(press_v / n))
            mae_v = float(np.mean(np.abs(e_loo)))
            q2_v = float(1.0 - press_v / sst) if sst > 1e-15 else (1.0 if press_v <= 1e-15 else 0.0)
            if all(math.isfinite(v) for v in (press_v, rmse_v, mae_v, q2_v)):
                press, loocv_rmse, loocv_mae, q2 = press_v, rmse_v, mae_v, q2_v
                loocv_method = "hat_matrix"
    elif n - 1 > p:
        # Có điểm 1 - h_ii <= 1e-10 nhưng mẫu còn đủ điểm (n - 1 > p): fit rời từng điểm độc lập
        e_loo_refit = np.zeros(n, dtype=float)
        refit_ok = True
        for i in range(n):
            mask = np.ones(n, dtype=bool)
            mask[i] = False
            try:
                beta_loo, _, _, _ = linalg.lstsq(X[mask], y_arr[mask])
                pred_i = float(X[i] @ beta_loo)
                err_i = float(y_arr[i] - pred_i)
                if not math.isfinite(err_i):
                    refit_ok = False
                    break
                e_loo_refit[i] = err_i
            except Exception:
                refit_ok = False
                break
        if refit_ok:
            press_v = float(np.sum(e_loo_refit ** 2))
            rmse_v = float(np.sqrt(press_v / n))
            mae_v = float(np.mean(np.abs(e_loo_refit)))
            q2_v = float(1.0 - press_v / sst) if sst > 1e-15 else (1.0 if press_v <= 1e-15 else 0.0)
            if all(math.isfinite(v) for v in (press_v, rmse_v, mae_v, q2_v)):
                press, loocv_rmse, loocv_mae, q2 = press_v, rmse_v, mae_v, q2_v
                loocv_method = "leave_one_out_refit"

    # 2. K-Fold CV: đảm bảo mỗi tập huấn luyện có ít nhất p điểm để ước lượng đủ hạng
    k_folds = 0
    for candidate_k in range(min(5, n), 1, -1):
        max_val_size = math.ceil(n / candidate_k)
        if n - max_val_size >= p:
            k_folds = candidate_k
            break
    if k_folds == 0 and n > p:
        k_folds = n

    kfold_rmse_mean: float | None = None
    kfold_rmse_std: float | None = None
    kfold_mae_mean: float | None = None
    kfold_r2_mean: float | None = None

    if k_folds >= 2:
        kf = KFold(n_splits=k_folds, shuffle=True, random_state=42)
        fold_rmses: list[float] = []
        fold_maes: list[float] = []
        fold_r2s: list[float] = []
        oof_pred = np.zeros(n, dtype=float)

        for train_idx, val_idx in kf.split(X):
            beta_f, _, _, _ = linalg.lstsq(X[train_idx], y_arr[train_idx])
            pred_val = X[val_idx] @ beta_f
            oof_pred[val_idx] = pred_val
            err_val = y_arr[val_idx] - pred_val
            fold_rmses.append(float(np.sqrt(np.mean(err_val ** 2))))
            fold_maes.append(float(np.mean(np.abs(err_val))))
            if len(val_idx) >= 2:
                sst_val = float(np.sum((y_arr[val_idx] - np.mean(y_arr[val_idx])) ** 2))
                if sst_val > 1e-15:
                    fold_r2s.append(float(1.0 - np.sum(err_val ** 2) / sst_val))

        kfold_rmse_mean = float(np.mean(fold_rmses))
        kfold_rmse_std = float(np.std(fold_rmses, ddof=0))
        kfold_mae_mean = float(np.mean(fold_maes))
        if fold_r2s:
            kfold_r2_mean = float(np.mean(fold_r2s))
        else:
            oof_sse = float(np.sum((y_arr - oof_pred) ** 2))
            kfold_r2_mean = float(1.0 - oof_sse / sst) if sst > 1e-15 else 1.0

    return {
        "press": press,
        "loocv_rmse": loocv_rmse,
        "loocv_mae": loocv_mae,
        "q2": q2,
        "loocv_method": loocv_method,
        "k_folds": int(k_folds),
        "kfold_rmse_mean": kfold_rmse_mean,
        "kfold_rmse_std": kfold_rmse_std,
        "kfold_mae_mean": kfold_mae_mean,
        "kfold_r2_mean": kfold_r2_mean,
    }


def _fit_fallback_models(
    X: np.ndarray,
    y_arr: np.ndarray,
    sst: float,
    has_outliers: bool,
    has_multicollinearity: bool,
) -> dict[str, dict[str, Any]]:
    """Tự động ước lượng mô hình dự phòng (Huber/RANSAC cho ngoại lai, RidgeCV cho đa cộng tuyến)."""
    fallbacks: dict[str, dict[str, Any]] = {}
    X_feat = X[:, 1:]
    if X_feat.shape[1] == 0:
        return fallbacks

    # Chuẩn hóa nội bộ giúp tối ưu L-BFGS của Huber và phạt L2 của Ridge bất biến theo thang đo biến
    means = np.mean(X_feat, axis=0)
    stds = np.std(X_feat, axis=0)
    safe_stds = np.where(stds > 1e-12, stds, 1.0)
    Z = (X_feat - means) / safe_stds

    def _metrics(y_pred: np.ndarray) -> tuple[float, float, float]:
        err = y_arr - y_pred
        sse_m = float(np.sum(err ** 2))
        rmse_m = float(np.sqrt(sse_m / len(y_arr)))
        mae_m = float(np.mean(np.abs(err)))
        r2_m = float(1.0 - sse_m / sst) if sst > 1e-15 else 1.0
        return rmse_m, mae_m, r2_m

    if has_outliers:
        # 1. Hồi quy bền vững HuberRegressor
        try:
            huber = HuberRegressor(max_iter=1000, alpha=0.0)
            huber.fit(Z, y_arr)
            w_orig = huber.coef_ / safe_stds
            b_orig = float(huber.intercept_ - np.sum(w_orig * means))
            y_pred_h = b_orig + X_feat @ w_orig
            rmse_h, mae_h, r2_h = _metrics(y_pred_h)
            fallbacks["huber"] = {
                "available": True,
                "coefficients": [b_orig] + [float(v) for v in w_orig],
                "rmse": rmse_h,
                "mae": mae_h,
                "r2": r2_h,
            }
        except Exception as exc:
            fallbacks["huber"] = {"available": False, "error": str(exc)}

        # 2. Hồi quy lấy mẫu đồng thuận RANSACRegressor (an toàn trên mẫu nhỏ)
        try:
            n_samples, n_feats = X_feat.shape
            min_samples = max(n_feats + 1, int(math.ceil(0.5 * n_samples)))
            if min_samples >= n_samples:
                raise ValueError("Số quan sát quá nhỏ để chạy RANSAC an toàn.")
            ransac = RANSACRegressor(min_samples=min_samples, random_state=42)
            ransac.fit(Z, y_arr)
            est = ransac.estimator_
            w_r = est.coef_ / safe_stds
            b_r = float(est.intercept_ - np.sum(w_r * means))
            y_pred_r = b_r + X_feat @ w_r
            rmse_r, mae_r, r2_r = _metrics(y_pred_r)
            inlier_mask = [bool(flag) for flag in ransac.inlier_mask_]
            fallbacks["ransac"] = {
                "available": True,
                "coefficients": [b_r] + [float(v) for v in w_r],
                "rmse": rmse_r,
                "mae": mae_r,
                "r2": r2_r,
                "inlier_count": int(sum(inlier_mask)),
                "inlier_mask": inlier_mask,
            }
        except Exception as exc:
            fallbacks["ransac"] = {"available": False, "error": str(exc)}

    if has_multicollinearity:
        # 3. Hồi quy RidgeCV chuẩn hóa để ổn định phương sai ước lượng hệ số
        try:
            alphas = np.logspace(-4, 4, 41)
            ridge = RidgeCV(alphas=alphas)
            ridge.fit(Z, y_arr)
            w_rg = ridge.coef_ / safe_stds
            b_rg = float(ridge.intercept_ - np.sum(w_rg * means))
            y_pred_rg = b_rg + X_feat @ w_rg
            rmse_rg, mae_rg, r2_rg = _metrics(y_pred_rg)
            fallbacks["ridge"] = {
                "available": True,
                "alpha": float(ridge.alpha_),
                "coefficients": [b_rg] + [float(v) for v in w_rg],
                "rmse": rmse_rg,
                "mae": mae_rg,
                "r2": r2_rg,
            }
        except Exception as exc:
            fallbacks["ridge"] = {"available": False, "error": str(exc)}

    return fallbacks


@dataclass
class RegressionResult:
    """Kết quả đầy đủ của một phiên hồi quy OLS kèm chẩn đoán, kiểm định chéo và dự phòng."""

    degree: int
    feature_names: list[str]
    n: int
    p: int
    df_resid: int
    df_model: int
    coefficients: list[float]
    std_errors: list[float]
    t_stats: list[float]
    p_values: list[float]
    conf_intervals: list[list[float]]
    sse: float
    ssr: float
    sst: float
    r2: float
    adj_r2: float
    f_stat: float
    f_pvalue: float
    rmse: float
    mae: float
    aic: float
    bic: float
    apa_jars_summary: str
    y_hat: list[float]
    residuals: list[float]
    design_matrix: list[list[float]]
    x_raw: list[Any]
    y_raw: list[float]
    exact_latex_steps: dict[str, Any] = field(default_factory=dict)
    diagnostics: dict[str, Any] = field(default_factory=dict)
    cv_metrics: dict[str, Any] = field(default_factory=dict)
    fallback_models: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    _xtx_inv: list[list[float]] = field(default_factory=list, repr=False)
    _mse: float = field(default=0.0, repr=False)
    _n_raw_features: int = field(default=1, repr=False)
    _x_min: list[float] = field(default_factory=list, repr=False)
    _x_max: list[float] = field(default_factory=list, repr=False)

    def to_dict(self) -> dict[str, Any]:
        """Chuyển kết quả hồi quy sang từ điển sạch chuẩn JSON (không chứa NaN/Inf)."""
        raw_payload = {
            "degree": self.degree,
            "feature_names": list(self.feature_names),
            "n": self.n,
            "p": self.p,
            "df_resid": self.df_resid,
            "df_model": self.df_model,
            "coefficients": list(self.coefficients),
            "std_errors": list(self.std_errors),
            "t_stats": list(self.t_stats),
            "p_values": list(self.p_values),
            "conf_intervals": [list(ci) for ci in self.conf_intervals],
            "sse": self.sse,
            "ssr": self.ssr,
            "sst": self.sst,
            "r2": self.r2,
            "adj_r2": self.adj_r2,
            "f_stat": self.f_stat,
            "f_pvalue": self.f_pvalue,
            "rmse": self.rmse,
            "mae": self.mae,
            "aic": self.aic,
            "bic": self.bic,
            "apa_jars_summary": self.apa_jars_summary,
            "y_hat": list(self.y_hat),
            "residuals": list(self.residuals),
            "design_matrix": [list(row) for row in self.design_matrix],
            "x_raw": list(self.x_raw),
            "y_raw": list(self.y_raw),
            "exact_latex_steps": dict(self.exact_latex_steps),
            "diagnostics": dict(self.diagnostics),
            "cv_metrics": dict(self.cv_metrics),
            "fallback_models": dict(self.fallback_models),
            "warnings": list(self.warnings),
        }
        return _sanitize_json_value(raw_payload)

    def predict(self, x_new: Any, alpha: float = 0.05) -> dict[str, Any]:
        """Dự báo giá trị trung bình, khoảng tin cậy (CI), khoảng dự báo (PI) và phát hiện ngoại suy.

        - Với 1 điểm đầu vào (số vô hướng cho mô hình 1 biến, hoặc vector 1 chiều [x_1, ..., x_k]
          cho mô hình k biến): trả về các giá trị vô hướng (float/bool) trong dict.
        - Với nhiều điểm đầu vào: trả về danh sách (list[float]/list[bool]) cho từng trường.
        """
        if not (0.0 < alpha < 1.0):
            raise ValueError("Mức ý nghĩa alpha phải nằm trong khoảng (0, 1).")

        arr = np.asarray(x_new, dtype=float)
        if np.any(~np.isfinite(arr)):
            raise ValueError("Giá trị x_new chứa NaN hoặc vô cực.")

        is_single = False
        if self._n_raw_features == 1:
            if arr.ndim == 0:
                is_single = True
                x_mat = arr.reshape(1, 1)
            elif arr.ndim == 1:
                if arr.shape[0] == 1:
                    is_single = True
                x_mat = arr.reshape(-1, 1)
            elif arr.ndim == 2 and arr.shape[1] == 1:
                x_mat = arr
            else:
                raise ValueError(
                    f"Mô hình 1 biến kỳ vọng x_new dạng số hoặc mảng 1 chiều, nhận shape={arr.shape}."
                )
        else:
            if arr.ndim == 1:
                if arr.shape[0] != self._n_raw_features:
                    raise ValueError(
                        f"Mô hình có {self._n_raw_features} biến độc lập nhưng x_new có {arr.shape[0]} phần tử."
                    )
                is_single = True
                x_mat = arr.reshape(1, self._n_raw_features)
            elif arr.ndim == 2 and arr.shape[1] == self._n_raw_features:
                x_mat = arr
            else:
                raise ValueError(
                    f"Kỳ vọng x_new có {self._n_raw_features} cột, nhận shape={arr.shape}."
                )

        X0 = _build_design_matrix(x_mat, self.degree, self._n_raw_features)
        beta = np.asarray(self.coefficients, dtype=float)
        xtx_inv = np.asarray(self._xtx_inv, dtype=float)

        y_hat_0 = X0 @ beta
        # Đòn bẩy điểm mới h_0 = x_0^T (X^T X)^+ x_0
        h0 = np.maximum(np.sum((X0 @ xtx_inv) * X0, axis=1), 0.0)
        se_mean = np.sqrt(np.maximum(self._mse * h0, 0.0))
        se_pred = np.sqrt(np.maximum(self._mse * (1.0 + h0), 0.0))

        has_df = self.df_resid > 0
        if has_df:
            t_crit = float(stats.t.ppf(1.0 - alpha / 2.0, df=self.df_resid))
            ci_low = [float(v) for v in (y_hat_0 - t_crit * se_mean)]
            ci_high = [float(v) for v in (y_hat_0 + t_crit * se_mean)]
            pi_low = [float(v) for v in (y_hat_0 - t_crit * se_pred)]
            pi_high = [float(v) for v in (y_hat_0 + t_crit * se_pred)]
        else:
            # Khi mô hình bão hòa bậc tự do (df_resid <= 0), không có giá trị tới hạn t hữu hạn
            ci_low = [None] * len(y_hat_0)
            ci_high = [None] * len(y_hat_0)
            pi_low = [None] * len(y_hat_0)
            pi_high = [None] * len(y_hat_0)

        # Phát hiện ngoại suy: nằm ngoài [min(x), max(x)] theo bất kỳ chiều nào hoặc h_0 > 2p/n
        x_min = np.asarray(self._x_min, dtype=float)
        x_max = np.asarray(self._x_max, dtype=float)
        out_of_range = np.any((x_mat < x_min) | (x_mat > x_max), axis=1)
        high_leverage = h0 > (2.0 * self.p / self.n)
        is_extrap = out_of_range | high_leverage

        if is_single:
            return {
                "y_hat": float(y_hat_0[0]),
                "se_mean": float(se_mean[0]),
                "se_pred": float(se_pred[0]),
                "ci_low": ci_low[0],
                "ci_high": ci_high[0],
                "pi_low": pi_low[0],
                "pi_high": pi_high[0],
                "leverage": float(h0[0]),
                "is_extrapolation": bool(is_extrap[0]),
            }

        return {
            "y_hat": [float(v) for v in y_hat_0],
            "se_mean": [float(v) for v in se_mean],
            "se_pred": [float(v) for v in se_pred],
            "ci_low": ci_low,
            "ci_high": ci_high,
            "pi_low": pi_low,
            "pi_high": pi_high,
            "leverage": [float(v) for v in h0],
            "is_extrapolation": [bool(v) for v in is_extrap],
        }


def fit_regression(
    x: Any,
    y: Any,
    degree: int = 1,
    feature_names: list[str] | None = None,
    alpha: float = 0.05,
    enable_fallback: bool = True,
    nan_policy: str = "raise",
) -> RegressionResult:
    """Khớp mô hình hồi quy OLS (đơn, đa thức bậc `degree` hoặc đa biến) kèm chẩn đoán đầy đủ.

    Tham số `nan_policy`:
    - `"raise"` (mặc định): báo lỗi `ValueError` ngay khi `x` hoặc `y` chứa `NaN`/`Inf`.
    - `"omit"`: tự động loại bỏ các dòng có `NaN`/`Inf`, ghi `n_dropped_nonfinite` vào
      `diagnostics` và thêm cảnh báo tiếng Việt vào `warnings`.
    """
    if degree < 1 or not isinstance(degree, int):
        raise ValueError("Bậc đa thức `degree` phải là số nguyên >= 1.")
    if not (0.0 < alpha < 1.0):
        raise ValueError("Mức ý nghĩa `alpha` phải nằm trong khoảng (0, 1).")
    if nan_policy not in ("raise", "omit"):
        raise ValueError(f"nan_policy không hợp lệ: {nan_policy!r} (chỉ hỗ trợ 'raise' hoặc 'omit').")

    y_list_orig = list(y) if not isinstance(y, np.ndarray) else y.ravel().tolist()
    y_arr = np.asarray(y, dtype=float).ravel()
    x_arr = np.asarray(x, dtype=float)

    if x_arr.ndim == 1:
        n_raw_features = 1
        x_mat_raw = x_arr.reshape(-1, 1)
        x_list_orig = list(x) if not isinstance(x, np.ndarray) else x_arr.tolist()
        x_raw_out: list[Any] = [float(v) for v in x_arr]
    elif x_arr.ndim == 2:
        if x_arr.shape[1] == 1:
            n_raw_features = 1
            x_mat_raw = x_arr
            x_list_orig = [row[0] for row in x] if not isinstance(x, np.ndarray) else x_arr[:, 0].tolist()
            x_raw_out = [float(v) for v in x_arr[:, 0]]
        else:
            if degree != 1:
                raise ValueError(
                    "Hồi quy đa thức bậc > 1 chỉ áp dụng cho biến độc lập 1 chiều; "
                    "với dữ liệu đa biến 2 chiều hãy đặt degree=1."
                )
            n_raw_features = x_arr.shape[1]
            x_mat_raw = x_arr
            x_list_orig = [list(row) for row in x] if not isinstance(x, np.ndarray) else x_arr.tolist()
            x_raw_out = [[float(v) for v in row] for row in x_arr]
    else:
        raise ValueError(f"Biến độc lập x phải có 1 hoặc 2 chiều, nhận ndim={x_arr.ndim}.")

    n_input = int(y_arr.shape[0])
    if x_mat_raw.shape[0] != n_input:
        raise ValueError(f"Số quan sát không khớp: x có {x_mat_raw.shape[0]} dòng, y có {n_input} giá trị.")

    valid_row_mask = np.all(np.isfinite(x_mat_raw), axis=1) & np.isfinite(y_arr)
    n_dropped_nonfinite = int(np.sum(~valid_row_mask))
    if n_dropped_nonfinite > 0:
        if nan_policy == "raise":
            raise ValueError("Dữ liệu đầu vào x hoặc y chứa giá trị NaN hoặc vô cực.")
        x_mat_raw = x_mat_raw[valid_row_mask]
        y_arr = y_arr[valid_row_mask]
        x_list_orig = [val for val, keep in zip(x_list_orig, valid_row_mask) if keep]
        y_list_orig = [val for val, keep in zip(y_list_orig, valid_row_mask) if keep]
        x_raw_out = [val for val, keep in zip(x_raw_out, valid_row_mask) if keep]

    n = int(y_arr.shape[0])
    # Chuẩn hóa tên đặc trưng tương ứng với các cột của ma trận thiết kế X
    X = _build_design_matrix(x_mat_raw, degree, n_raw_features)
    _, p = X.shape
    if n < p:
        raise ValueError(
            f"Số quan sát hợp lệ n={n} nhỏ hơn số tham số cần ước lượng p={p}"
            + (f" (sau khi loại bỏ {n_dropped_nonfinite} dòng NaN/Inf)." if n_dropped_nonfinite > 0 else ".")
        )

    if feature_names is None:
        if n_raw_features == 1:
            names = ["Intercept"] + ["x" if d == 1 else f"x^{d}" for d in range(1, degree + 1)]
        else:
            names = ["Intercept"] + [f"x_{j}" for j in range(1, n_raw_features + 1)]
    else:
        fn_list = list(feature_names)
        if len(fn_list) == p:
            names = fn_list
        elif n_raw_features == 1 and len(fn_list) == 1:
            base = fn_list[0]
            names = ["Intercept"] + [base if d == 1 else f"{base}^{d}" for d in range(1, degree + 1)]
        elif len(fn_list) == p - 1:
            names = ["Intercept"] + fn_list
        else:
            raise ValueError(
                f"Độ dài feature_names ({len(fn_list)}) không khớp số tham số p={p} hoặc số biến p-1={p - 1}."
            )

    # Giải OLS bằng scipy.linalg.lstsq (dựa trên phân rã SVD ổn định số học)
    beta, _, _, singular_values = linalg.lstsq(X, y_arr)
    y_hat = X @ beta
    residuals = y_arr - y_hat

    df_model = p - 1
    df_resid = n - p
    y_mean = float(np.mean(y_arr))
    sse = float(np.sum(residuals ** 2))
    sst = float(np.sum((y_arr - y_mean) ** 2))
    ssr = float(np.sum((y_hat - y_mean) ** 2))

    mse = sse / df_resid if df_resid > 0 else 0.0
    rmse = float(np.sqrt(sse / n))
    mae = float(np.mean(np.abs(residuals)))

    if sst > 1e-15:
        r2 = float(1.0 - sse / sst)
    else:
        r2 = 1.0 if sse <= 1e-15 else 0.0
    adj_r2 = float(1.0 - (1.0 - r2) * (n - 1) / df_resid) if (df_resid > 0 and n > 1) else r2

    if df_model > 0 and df_resid > 0:
        msr = ssr / df_model
        if mse > 1e-30:
            f_stat = float(msr / mse)
            f_pvalue = float(stats.f.sf(f_stat, df_model, df_resid))
        else:
            f_stat = float("inf") if msr > 1e-30 else 0.0
            f_pvalue = 0.0 if msr > 1e-30 else 1.0
    else:
        f_stat = 0.0
        f_pvalue = 1.0

    # AIC và BIC theo hàm hợp lý chuẩn Gaussian (gồm p tham số hồi quy + 1 tham số phương sai)
    sigma2_mle = max(sse / n, 1e-300)
    log_lik = -0.5 * n * (math.log(2.0 * math.pi * sigma2_mle) + 1.0)
    k_params = p + 1
    aic = float(-2.0 * log_lik + 2.0 * k_params)
    bic = float(-2.0 * log_lik + k_params * math.log(n))

    # Tính (X^T X)^+ và đường chéo ma trận Hat trực tiếp từ phân rã SVD của X để tránh mất chữ số có nghĩa
    U, s_vals, Vt = linalg.svd(X, full_matrices=False)
    tol_svd = max(X.shape) * np.finfo(float).eps * (float(s_vals[0]) if len(s_vals) else 1.0)
    valid_sv = s_vals > tol_svd
    s_inv = np.where(valid_sv, 1.0 / np.where(valid_sv, s_vals, 1.0), 0.0)
    xtx_inv = (Vt.T * (s_inv ** 2)) @ Vt
    leverage = np.clip(np.sum(U[:, valid_sv] ** 2, axis=1), 0.0, 1.0)

    if len(s_vals) > 0 and s_vals[-1] > 1e-30:
        condition_number = float(s_vals[0] / s_vals[-1])
    else:
        condition_number = float("inf")

    cov_beta = mse * xtx_inv
    std_errors_arr = np.sqrt(np.maximum(np.diag(cov_beta), 0.0))
    t_stats_list: list[float] = []
    p_vals_list: list[float] = []
    ci_list: list[list[float]] = []
    t_crit = float(stats.t.ppf(1.0 - alpha / 2.0, df=df_resid)) if df_resid > 0 else float("nan")

    for b_j, se_j in zip(beta, std_errors_arr):
        b_f = float(b_j)
        se_f = float(se_j)
        if df_resid <= 0:
            t_j = float("nan")
            p_j = float("nan")
            ci_j = [float("nan"), float("nan")]
        else:
            if se_f > 1e-30:
                t_j = b_f / se_f
                p_j = float(2.0 * stats.t.sf(abs(t_j), df=df_resid))
            else:
                t_j = 0.0 if abs(b_f) <= 1e-30 else math.copysign(float("inf"), b_f)
                p_j = 1.0 if abs(b_f) <= 1e-30 else 0.0
            ci_j = [float(b_f - t_crit * se_f), float(b_f + t_crit * se_f)]
        t_stats_list.append(float(t_j))
        p_vals_list.append(float(p_j))
        ci_list.append(ci_j)

    # Tóm tắt chuẩn APA 7 JARS
    f_str = f"{f_stat:.2f}" if math.isfinite(f_stat) else "inf"
    apa_jars_summary = (
        f"F({df_model}, {df_resid}) = {f_str}, {_format_apa_p(f_pvalue)}, "
        f"R^2 = {_format_apa_bounded(r2)}, Adj. R^2 = {_format_apa_bounded(adj_r2)}, "
        f"RMSE = {rmse:.3f}"
    )

    # Nhận diện khớp chính xác số học (dữ liệu không nhiễu, kể cả ở thang đo 1e7)
    # để tránh nhiễu làm tròn float kích hoạt nhầm chẩn đoán ngoại lai và Huber/RANSAC.
    y_std = float(np.std(y_arr))
    s_resid = math.sqrt(mse) if mse > 0.0 else 0.0
    is_exact_fit = (sse <= 1e-20 * max(1.0, sst)) or (s_resid <= 1e-11 * max(1.0, y_std))

    # Chẩn đoán phần dư, đòn bẩy, ngoại lai & đa cộng tuyến
    if is_exact_fit:
        shapiro_stat, shapiro_p = 1.0, 1.0
        durbin_watson = 2.0
        bp_lm, bp_p = 0.0, 1.0
    else:
        if n >= 3 and float(np.ptp(residuals)) > 1e-15:
            sh_stat, sh_p = stats.shapiro(residuals)
            shapiro_stat, shapiro_p = float(sh_stat), float(sh_p)
        else:
            shapiro_stat, shapiro_p = 1.0, 1.0

        if sse > 1e-30 and n >= 2:
            durbin_watson = float(np.sum(np.diff(residuals) ** 2) / sse)
        else:
            durbin_watson = 2.0

        bp_lm, bp_p = _compute_breusch_pagan(X, residuals)

    # Phần dư chuẩn hóa ngoài (externally studentized residuals) & khoảng cách Cook
    stud_res = np.zeros(n, dtype=float)
    cooks_d = np.zeros(n, dtype=float)
    if not is_exact_fit:
        for i in range(n):
            omh = 1.0 - float(leverage[i])
            if s_resid <= 1e-15 or omh <= 1e-12:
                stud_res[i] = 0.0
                cooks_d[i] = 0.0
                continue
            r_int = float(residuals[i]) / (s_resid * math.sqrt(omh))
            cooks_d[i] = (r_int ** 2 / p) * (float(leverage[i]) / omh)
            if df_resid > 1:
                denom = df_resid - r_int ** 2
                if denom > 1e-12:
                    stud_res[i] = r_int * math.sqrt((df_resid - 1.0) / denom)
                else:
                    stud_res[i] = math.copysign(1e6, r_int)
            else:
                stud_res[i] = r_int

    cooks_threshold = 4.0 / n
    max_cooks_d = float(np.max(cooks_d)) if n > 0 else 0.0
    outlier_indices = (
        []
        if is_exact_fit
        else [
            int(i)
            for i in range(n)
            if (cooks_d[i] > cooks_threshold) or (abs(stud_res[i]) > 3.0)
        ]
    )

    # Phát hiện điểm đòn bẩy cực đoan che khuất phần dư (Leverage Masking):
    # Do h_ii luôn <= 1.0, trần 0.95 bảo đảm vẫn bắt đúng điểm h_ii -> 1 trên mẫu nhỏ (n=5, p=2).
    if n >= 5 and df_resid > 0:
        high_lev_threshold = min(0.95, max(0.85, 3.0 * p / n))
        high_leverage_indices = [int(i) for i in range(n) if float(leverage[i]) > high_lev_threshold]
    else:
        high_lev_threshold = 0.85
        high_leverage_indices = []

    vif_map, max_vif = _compute_vif(X, names)

    diagnostics = {
        "shapiro_stat": shapiro_stat,
        "shapiro_p": shapiro_p,
        "durbin_watson": durbin_watson,
        "breusch_pagan_lm": bp_lm,
        "breusch_pagan_p": bp_p,
        "leverage": [float(v) for v in leverage],
        "high_leverage_indices": high_leverage_indices,
        "studentized_residuals": [float(v) for v in stud_res],
        "cooks_distance": [float(v) for v in cooks_d],
        "max_cooks_d": max_cooks_d,
        "outlier_indices": outlier_indices,
        "vif": vif_map,
        "max_vif": max_vif,
        "condition_number": condition_number,
        "n_dropped_nonfinite": n_dropped_nonfinite,
    }

    # Kiểm định chéo (LOOCV chính xác qua ma trận Hat / fit rời an toàn + K-Fold CV)
    cv_metrics = _compute_cv_metrics(X, y_arr, residuals, leverage, sst, df_resid)

    # Xuất các bước giải tích phân số chính xác (khi n <= 30 và p <= 5)
    exact_latex_steps = _compute_exact_latex_steps(
        x_orig=x_list_orig,
        y_orig=y_list_orig,
        degree=degree,
        n_raw_features=n_raw_features,
        feature_names=names,
        beta_float=[float(v) for v in beta],
    )

    # Cảnh báo vi phạm giả định và kích hoạt mô hình dự phòng tự động
    warnings_list: list[str] = []
    has_outliers = bool(outlier_indices)
    has_real_noise = sse > 1e-18 * max(1.0, sst)
    has_leverage_masking = bool(high_leverage_indices) and has_real_noise
    has_multicollinearity = (max_vif > 10.0) or (condition_number > 1e8)

    if n_dropped_nonfinite > 0:
        warnings_list.append(
            f"Đã loại bỏ {n_dropped_nonfinite} quan sát chứa NaN/Inf theo nan_policy='omit' "
            f"(còn lại n = {n} quan sát hợp lệ)."
        )
    if df_resid <= 0 or cv_metrics["loocv_rmse"] is None:
        warnings_list.append(
            f"Mô hình bão hòa bậc tự do (n = {n}, p = {p}, df_resid = {df_resid}): "
            "không đủ bậc tự do để tính sai số chuẩn, kiểm định t/F hay kiểm định chéo LOOCV."
        )
    if has_outliers:
        max_abs_stud = float(np.max(np.abs(stud_res))) if n > 0 else 0.0
        warnings_list.append(
            f"Phát hiện {len(outlier_indices)} điểm ngoại lai/ảnh hưởng mạnh tại chỉ số {outlier_indices} "
            f"(max Cook's D = {max_cooks_d:.3f} > ngưỡng 4/n = {cooks_threshold:.3f}, "
            f"max |r_stud| = {max_abs_stud:.2f})."
            + (" Đã tự động kích hoạt mô hình dự phòng Huber và RANSAC." if enable_fallback else "")
        )
    if has_leverage_masking:
        warnings_list.append(
            f"Phát hiện {len(high_leverage_indices)} điểm đòn bẩy cực đoan che khuất phần dư tại chỉ số "
            f"{high_leverage_indices} (h_ii > {high_lev_threshold:.2f} khi dữ liệu có nhiễu thực)."
            + (
                " Đã tự động kích hoạt mô hình dự phòng Huber và RANSAC để đối chứng bền vững."
                if enable_fallback
                else ""
            )
        )
    if has_multicollinearity:
        cond_str = f"{condition_number:.2e}" if math.isfinite(condition_number) else "inf"
        warnings_list.append(
            f"Phát hiện dấu hiệu đa cộng tuyến hoặc ma trận thiết kế điều kiện xấu "
            f"(max VIF = {max_vif:.2f}, chỉ số điều kiện κ(X) = {cond_str})."
            + (" Đã tự động kích hoạt mô hình dự phòng RidgeCV." if enable_fallback else "")
        )
    if shapiro_p < 0.05:
        warnings_list.append(
            f"Kiểm định Shapiro-Wilk cho p = {shapiro_p:.4f} < 0.05: phần dư có dấu hiệu lệch khỏi phân phối chuẩn."
        )
    if durbin_watson < 1.5 or durbin_watson > 2.5:
        warnings_list.append(
            f"Thống kê Durbin-Watson = {durbin_watson:.3f} nằm ngoài khoảng an toàn [1.5, 2.5]: "
            "cần xem xét khả năng tự tương quan phần dư bậc 1."
        )
    if bp_p < 0.05:
        warnings_list.append(
            f"Kiểm định Breusch-Pagan cho p = {bp_p:.4f} < 0.05: có dấu hiệu phương sai sai số thay đổi."
        )

    fallback_models: dict[str, Any] = {}
    trigger_robust = has_outliers or has_leverage_masking
    if enable_fallback and (trigger_robust or has_multicollinearity):
        fallback_models = _fit_fallback_models(
            X=X,
            y_arr=y_arr,
            sst=sst,
            has_outliers=trigger_robust,
            has_multicollinearity=has_multicollinearity,
        )

    return RegressionResult(
        degree=degree,
        feature_names=names,
        n=n,
        p=p,
        df_resid=df_resid,
        df_model=df_model,
        coefficients=[float(v) for v in beta],
        std_errors=[float(v) for v in std_errors_arr],
        t_stats=t_stats_list,
        p_values=p_vals_list,
        conf_intervals=ci_list,
        sse=sse,
        ssr=ssr,
        sst=sst,
        r2=r2,
        adj_r2=adj_r2,
        f_stat=f_stat,
        f_pvalue=f_pvalue,
        rmse=rmse,
        mae=mae,
        aic=aic,
        bic=bic,
        apa_jars_summary=apa_jars_summary,
        y_hat=[float(v) for v in y_hat],
        residuals=[float(v) for v in residuals],
        design_matrix=[[float(v) for v in row] for row in X],
        x_raw=x_raw_out,
        y_raw=[float(v) for v in y_arr],
        exact_latex_steps=exact_latex_steps,
        diagnostics=diagnostics,
        cv_metrics=cv_metrics,
        fallback_models=fallback_models,
        warnings=warnings_list,
        _xtx_inv=[[float(v) for v in row] for row in xtx_inv],
        _mse=float(mse),
        _n_raw_features=n_raw_features,
        _x_min=[float(v) for v in np.min(x_mat_raw, axis=0)],
        _x_max=[float(v) for v in np.max(x_mat_raw, axis=0)],
    )


def compare_regression_models(
    x: Any,
    y: Any,
    degrees: tuple[int, ...] = (1, 2, 3),
    nan_policy: str = "raise",
) -> dict[str, Any]:
    """Khớp và so sánh nhiều bậc mô hình đa thức bằng AIC, BIC, LOOCV RMSE, Q^2 và K-Fold CV."""
    if not degrees:
        raise ValueError("Danh sách `degrees` không được rỗng.")
    if nan_policy not in ("raise", "omit"):
        raise ValueError(f"nan_policy không hợp lệ: {nan_policy!r} (chỉ hỗ trợ 'raise' hoặc 'omit').")

    y_arr = np.asarray(y, dtype=float).ravel()
    x_arr = np.asarray(x, dtype=float)
    x_mat_check = x_arr.reshape(-1, 1) if x_arr.ndim == 1 else x_arr
    if x_mat_check.shape[0] != y_arr.shape[0]:
        raise ValueError(
            f"Số quan sát không khớp: x có {x_mat_check.shape[0]} dòng, y có {y_arr.shape[0]} giá trị."
        )
    valid_mask = np.all(np.isfinite(x_mat_check), axis=1) & np.isfinite(y_arr)
    n_dropped = int(np.sum(~valid_mask))
    if n_dropped > 0 and nan_policy == "raise":
        raise ValueError("Dữ liệu đầu vào x hoặc y chứa giá trị NaN hoặc vô cực.")

    n = int(np.sum(valid_mask)) if nan_policy == "omit" else len(y_arr)
    comparison_table: list[dict[str, Any]] = []
    models: dict[int, RegressionResult] = {}
    overfitting_warnings: list[str] = []

    if n_dropped > 0 and nan_policy == "omit":
        overfitting_warnings.append(
            f"Đã loại bỏ {n_dropped} quan sát chứa NaN/Inf theo nan_policy='omit' trước khi so sánh bậc mô hình (còn n = {n})."
        )

    for deg in sorted(set(int(d) for d in degrees)):
        if deg < 1:
            raise ValueError(f"Bậc đa thức không hợp lệ: {deg}")
        if deg + 1 >= n:
            overfitting_warnings.append(
                f"Bỏ qua bậc {deg} vì số tham số p = {deg + 1} lớn hơn hoặc bằng số quan sát n = {n} (không đủ bậc tự do)."
            )
            continue

        res = fit_regression(x, y, degree=deg, enable_fallback=True, nan_policy=nan_policy)
        models[deg] = res
        comparison_table.append(
            {
                "degree": deg,
                "p": res.p,
                "sse": res.sse,
                "r2": res.r2,
                "adj_r2": res.adj_r2,
                "aic": res.aic,
                "bic": res.bic,
                "rmse": res.rmse,
                "loocv_rmse": res.cv_metrics["loocv_rmse"],
                "q2": res.cv_metrics["q2"],
                "kfold_rmse_mean": res.cv_metrics["kfold_rmse_mean"],
            }
        )

    if not comparison_table:
        raise ValueError("Không có bậc đa thức nào khả thi với số lượng quan sát hiện tại.")

    finite_loocv = [
        row
        for row in comparison_table
        if row["loocv_rmse"] is not None and math.isfinite(row["loocv_rmse"])
    ]
    best_by_loocv = (
        min(finite_loocv, key=lambda r: r["loocv_rmse"])["degree"]
        if finite_loocv
        else comparison_table[0]["degree"]
    )
    best_by_bic = min(comparison_table, key=lambda r: r["bic"])["degree"]

    # Phát hiện các bậc có dấu hiệu quá khớp: R^2 mẫu tăng nhưng sai số kiểm định chéo LOOCV xấu đi
    best_loocv_val = min(
        (r["loocv_rmse"] for r in finite_loocv),
        default=float("inf"),
    )
    for idx, row in enumerate(comparison_table):
        deg = row["degree"]
        loocv_r = row["loocv_rmse"]
        q2_val = row["q2"]
        loocv_ok = loocv_r is not None and math.isfinite(loocv_r)
        q2_ok = q2_val is not None and math.isfinite(q2_val)

        if q2_ok and q2_val < 0.0:
            overfitting_warnings.append(
                f"Mô hình bậc {deg} có Q^2 = {q2_val:.3f} < 0: khả năng dự báo ngoài mẫu kém hơn giá trị trung bình (quá khớp nghiêm trọng)."
            )
        elif idx > 0 and loocv_ok:
            prev = comparison_table[idx - 1]
            prev_loocv = prev["loocv_rmse"]
            if (
                prev_loocv is not None
                and math.isfinite(prev_loocv)
                and row["r2"] > prev["r2"]
                and loocv_r > prev_loocv * 1.15
            ):
                overfitting_warnings.append(
                    f"Mô hình bậc {deg} tăng R^2 huấn luyện (từ {prev['r2']:.3f} lên {row['r2']:.3f}) "
                    f"nhưng LOOCV RMSE xấu đi (từ {prev_loocv:.3f} lên {loocv_r:.3f}), cảnh báo quá khớp."
                )
        if row["degree"] > best_by_loocv and loocv_ok and q2_ok and best_loocv_val > 0:
            if row["r2"] - q2_val > 0.15 and not any(f"bậc {deg}" in w for w in overfitting_warnings):
                overfitting_warnings.append(
                    f"Mô hình bậc {deg} có độ chênh R^2 - Q^2 = {row['r2'] - q2_val:.3f} lớn, nên ưu tiên bậc gọn hơn."
                )
        if n - row["p"] <= 2:
            overfitting_warnings.append(
                f"Mô hình bậc {deg} chỉ còn {n - row['p']} bậc tự do phần dư, kết quả suy diễn thiếu ổn định."
            )

    return {
        "comparison_table": comparison_table,
        "best_degree_by_loocv": int(best_by_loocv),
        "best_degree_by_bic": int(best_by_bic),
        "overfitting_warnings": overfitting_warnings,
        "n_dropped_nonfinite": n_dropped,
        "models": models,
    }


def plot_regression_diagnostics(
    result: RegressionResult,
    out_png: str,
    dpi: int = 300,
    xlabel: str = "Biến độc lập $x$",
    ylabel: str = "Biến phụ thuộc $y$",
) -> str:
    """Vẽ biểu đồ chẩn đoán hồi quy 2 khung chuẩn STIX 300 DPI (Khớp CI/PI & Residuals vs Fitted)."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    out_abs = os.path.abspath(out_png)
    out_dir = os.path.dirname(out_abs)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    rc_style = {
        "mathtext.fontset": "stix",
        "font.family": "serif",
        "font.serif": ["Times New Roman", "STIXGeneral", "DejaVu Serif"],
        "axes.edgecolor": "#333333",
        "axes.linewidth": 0.85,
        "axes.grid": True,
        "grid.color": "#D9D9D9",
        "grid.linestyle": "--",
        "grid.linewidth": 0.6,
        "xtick.direction": "out",
        "ytick.direction": "out",
    }

    y_arr = np.asarray(result.y_raw, dtype=float)
    y_hat = np.asarray(result.y_hat, dtype=float)
    residuals = np.asarray(result.residuals, dtype=float)
    outliers = set(result.diagnostics.get("outlier_indices", []))
    cooks_d = result.diagnostics.get("cooks_distance", [0.0] * result.n)

    with matplotlib.rc_context(rc_style):
        fig, (ax_fit, ax_res) = plt.subplots(1, 2, figsize=(10.6, 4.4))
        fig.patch.set_facecolor("white")

        inlier_mask = np.array([i not in outliers for i in range(result.n)], dtype=bool)
        outlier_mask = ~inlier_mask

        # Khung trái: Dữ liệu, đường khớp OLS, dải 95% CI, biên 95% PI và đường Robust Huber (nếu có)
        if result._n_raw_features == 1:
            x_arr = np.asarray(result.x_raw, dtype=float)
            x_span = float(np.max(x_arr) - np.min(x_arr))
            pad = 0.04 * x_span if x_span > 0 else 1.0
            x_grid = np.linspace(float(np.min(x_arr)) - pad, float(np.max(x_arr)) + pad, 200)
            pred_grid = result.predict(x_grid, alpha=0.05)

            y_line = np.asarray(pred_grid["y_hat"], dtype=float)
            has_intervals = (
                result.df_resid > 0
                and pred_grid["ci_low"][0] is not None
                and pred_grid["pi_low"][0] is not None
            )
            if has_intervals:
                ci_lo = np.asarray(pred_grid["ci_low"], dtype=float)
                ci_hi = np.asarray(pred_grid["ci_high"], dtype=float)
                pi_lo = np.asarray(pred_grid["pi_low"], dtype=float)
                pi_hi = np.asarray(pred_grid["pi_high"], dtype=float)

                ax_fit.fill_between(
                    x_grid,
                    ci_lo,
                    ci_hi,
                    color="#2B6CB0",
                    alpha=0.20,
                    label="95% CI (trung bình)",
                    zorder=1,
                )
                ax_fit.plot(
                    x_grid,
                    pi_lo,
                    color="#2B6CB0",
                    linestyle="--",
                    linewidth=1.1,
                    alpha=0.80,
                    label="95% PI (dự báo)",
                    zorder=2,
                )
                ax_fit.plot(
                    x_grid,
                    pi_hi,
                    color="#2B6CB0",
                    linestyle="--",
                    linewidth=1.1,
                    alpha=0.80,
                    zorder=2,
                )
            ax_fit.plot(
                x_grid,
                y_line,
                color="#1B365D",
                linewidth=1.9,
                label=f"Khớp OLS (bậc {result.degree})",
                zorder=3,
            )

            # Vẽ thêm đường dự phòng Robust Huber nếu đã kích hoạt
            huber_info = result.fallback_models.get("huber")
            if isinstance(huber_info, dict) and huber_info.get("available"):
                X_grid_design = _build_design_matrix(x_grid.reshape(-1, 1), result.degree, 1)
                y_huber = X_grid_design @ np.asarray(huber_info["coefficients"], dtype=float)
                ax_fit.plot(
                    x_grid,
                    y_huber,
                    color="#C05621",
                    linestyle="-.",
                    linewidth=1.7,
                    label="Dự phòng Robust Huber",
                    zorder=4,
                )

            if np.any(inlier_mask):
                ax_fit.scatter(
                    x_arr[inlier_mask],
                    y_arr[inlier_mask],
                    color="#1B365D",
                    s=36,
                    edgecolors="white",
                    linewidths=0.6,
                    label="Dữ liệu quan sát",
                    zorder=5,
                )
            if np.any(outlier_mask):
                ax_fit.scatter(
                    x_arr[outlier_mask],
                    y_arr[outlier_mask],
                    color="#B22222",
                    s=54,
                    marker="D",
                    edgecolors="white",
                    linewidths=0.7,
                    label="Ngoại lai (Cook's D cao)",
                    zorder=6,
                )

            ax_fit.set_xlabel(xlabel, fontsize=10.5)
            ax_fit.set_ylabel(ylabel, fontsize=10.5)
            ax_fit.set_title("Khớp hồi quy OLS & Dải tin cậy / dự báo 95%", fontsize=11, pad=8)
        else:
            # Trường hợp đa biến: vẽ Quan sát y theo Giá trị dự đoán y_hat kèm đường y = y_hat
            lo_v = float(min(np.min(y_arr), np.min(y_hat)))
            hi_v = float(max(np.max(y_arr), np.max(y_hat)))
            ax_fit.plot(
                [lo_v, hi_v],
                [lo_v, hi_v],
                color="#1B365D",
                linestyle="--",
                linewidth=1.4,
                label="Đường khớp lý tưởng $y = \\hat{y}$",
                zorder=2,
            )
            if np.any(inlier_mask):
                ax_fit.scatter(
                    y_hat[inlier_mask],
                    y_arr[inlier_mask],
                    color="#1B365D",
                    s=36,
                    edgecolors="white",
                    linewidths=0.6,
                    label="Quan sát",
                    zorder=4,
                )
            if np.any(outlier_mask):
                ax_fit.scatter(
                    y_hat[outlier_mask],
                    y_arr[outlier_mask],
                    color="#B22222",
                    s=54,
                    marker="D",
                    edgecolors="white",
                    linewidths=0.7,
                    label="Ngoại lai",
                    zorder=5,
                )
            ax_fit.set_xlabel("Giá trị dự đoán $\\hat{y}$", fontsize=10.5)
            ax_fit.set_ylabel(ylabel, fontsize=10.5)
            ax_fit.set_title("So sánh giá trị quan sát $y$ và dự đoán $\\hat{y}$", fontsize=11, pad=8)

        ax_fit.legend(loc="best", fontsize=8.3, framealpha=0.92, edgecolor="#CCCCCC")

        # Khung phải: Residuals vs Fitted kèm đường 0 và nhãn các điểm ngoại lai Cook's D cao
        ax_res.axhline(0.0, color="#333333", linestyle="--", linewidth=1.1, zorder=1)
        if result._mse > 0:
            two_s = 2.0 * math.sqrt(result._mse)
            ax_res.axhline(two_s, color="#888888", linestyle=":", linewidth=0.85, zorder=1)
            ax_res.axhline(-two_s, color="#888888", linestyle=":", linewidth=0.85, zorder=1)

        if np.any(inlier_mask):
            ax_res.scatter(
                y_hat[inlier_mask],
                residuals[inlier_mask],
                color="#1B365D",
                s=36,
                edgecolors="white",
                linewidths=0.6,
                label="Phần dư chuẩn",
                zorder=3,
            )
        ax_res.margins(x=0.12, y=0.16)
        if np.any(outlier_mask):
            ax_res.scatter(
                y_hat[outlier_mask],
                residuals[outlier_mask],
                color="#B22222",
                s=56,
                marker="D",
                edgecolors="white",
                linewidths=0.7,
                label="Điểm Cook's D cao",
                zorder=4,
            )
            x_min_r, x_max_r = ax_res.get_xlim()
            y_min_r, y_max_r = ax_res.get_ylim()
            x_span_r = max(x_max_r - x_min_r, 1e-12)
            y_span_r = max(y_max_r - y_min_r, 1e-12)
            for idx in sorted(outliers):
                x_frac = (y_hat[idx] - x_min_r) / x_span_r
                y_frac = (residuals[idx] - y_min_r) / y_span_r
                # Đảo hướng nhãn khi điểm gần mép phải/trên/dưới để không cắt viền hay tràn khung
                if x_frac > 0.65:
                    dx, ha = -7, "right"
                else:
                    dx, ha = 7, "left"
                if y_frac > 0.80:
                    dy, va = -9, "top"
                elif y_frac < 0.20:
                    dy, va = 8, "bottom"
                elif residuals[idx] >= 0:
                    dy, va = 7, "bottom"
                else:
                    dy, va = -8, "top"
                ax_res.annotate(
                    f"#{idx} (D={cooks_d[idx]:.2f})",
                    xy=(y_hat[idx], residuals[idx]),
                    xytext=(dx, dy),
                    textcoords="offset points",
                    ha=ha,
                    va=va,
                    fontsize=8.0,
                    color="#8B0000",
                    fontweight="bold",
                    bbox={"boxstyle": "round,pad=0.15", "facecolor": "white", "edgecolor": "none", "alpha": 0.78},
                    zorder=5,
                )

        ax_res.set_xlabel("Giá trị khớp $\\hat{y}$", fontsize=10.5)
        ax_res.set_ylabel("Phần dư $e = y - \\hat{y}$", fontsize=10.5)
        ax_res.set_title("Biểu đồ phần dư (Residuals vs Fitted)", fontsize=11, pad=8)
        if outliers:
            ax_res.legend(loc="best", fontsize=8.3, framealpha=0.92, edgecolor="#CCCCCC")

        fig.tight_layout(pad=1.4)
        fig.savefig(out_abs, dpi=dpi, bbox_inches="tight", facecolor="white")
        plt.close(fig)

    return out_abs


__all__ = [
    "RegressionResult",
    "compare_regression_models",
    "fit_regression",
    "plot_regression_diagnostics",
]
