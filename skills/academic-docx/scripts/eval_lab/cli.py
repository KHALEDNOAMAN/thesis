"""
Bộ điều phối chạy toàn bộ bộ kiểm định đa tầng (Evaluation Suite CLI),
sinh báo cáo định lượng JSON (`allow_nan=False`), `BENCHMARK_REPORT.md`,
3 biểu đồ PNG 300 DPI chuẩn STIX và tự động xuất `dashboard.html` tự chứa.
"""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
import json
import math
import os
import pathlib
import sys
import time
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.font_manager as fm  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
REFERENCES_DIR = SCRIPTS_DIR.parent / "references"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import check_docx as cdx  # noqa: E402

from eval_lab.corpus_simulator import (  # noqa: E402
    anonymize_path_label,
    build_builtin_scenarios,
    discover_sample_corpus,
    redact_pii_text,
)
from eval_lab.pipeline_scorer import (  # noqa: E402
    AXIS_MAX_WEIGHTS,
    PASS_SCORE_THRESHOLD,
    STAGE_DEFINITIONS,
    compare_with_baseline,
    compute_stability_metrics,
    evaluate_scenario,
    run_regression_stress_suite,
    sanitize_json_finite,
)


AXIS_LABELS_VI: dict[str, str] = {
    "intake_precision": "Chính xác đầu vào",
    "math_regression_integrity": "Toán, Hồi quy & OMML",
    "structural_compliance": "Cấu trúc 12 cổng",
    "citation_and_verifiability": "Trích dẫn & Xác minh",
    "prose_naturalness_de_ai": "Văn phong tự nhiên",
    "forensic_and_pdf_hygiene": "Vệ sinh gói & PDF",
}

STAGE_NOTES_VI: dict[str, str] = {
    "discovery_and_intake": "Quét mẫu an toàn Windows, nhận diện thể loại Bayesian, kiểm toán rubric và lọc MMR.",
    "computation_and_regression": "Chạy hồi quy SVD, kiểm chứng chéo CrossVerifier, kiểm định cây OMML và nguồn ISBN/DOI.",
    "document_synthesis": "Tổng hợp tệp DOCX thật bằng templates_gallery/docx_helpers và làm sạch gói XML.",
    "preflight_and_rubric_grading": "Kiểm tra đủ 12 cổng check_docx, chấm 6 trục 100 điểm và đo burstiness độ dài câu.",
    "cross_trial_stability": "Tính Mean, SD, CV%, 95% Bootstrap CI, Pass@1, Pass@k và đối chiếu baseline.",
}


def _configure_chart_rc() -> dict[str, Any]:
    """Cấu hình kiểu biên tập học thuật STIX + Times New Roman, bỏ khung thừa và lưới rậm."""
    available = {f.name for f in fm.fontManager.ttflist}
    font_family = "Times New Roman" if "Times New Roman" in available else "STIXGeneral"
    return {
        "mathtext.fontset": "stix",
        "font.family": font_family,
        "font.serif": ["Times New Roman", "STIXGeneral", "DejaVu Serif"],
        "axes.edgecolor": "#475569",
        "axes.linewidth": 0.8,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.grid": False,
        "axes.unicode_minus": True,
        "xtick.color": "#334155",
        "ytick.color": "#334155",
        "text.color": "#0F172A",
    }


def _render_stage_waterfall_and_axes_png(summary: dict[str, Any], out_png: pathlib.Path) -> None:
    """Biểu đồ 1: Hiệu suất 5 bước kiểm định (trái) và Điểm trung bình 6 trục /100 (phải)."""
    stages = summary.get("stages", [])
    axes_sum = summary.get("axes_summary", {})

    with matplotlib.rc_context(_configure_chart_rc()):
        fig, (ax_l, ax_r) = plt.subplots(1, 2, figsize=(12.2, 4.7))
        fig.patch.set_facecolor("white")

        # Khung trái: Tỷ lệ đạt & độ trễ trung bình 5 bước
        st_labels = [s["label"] for s in stages]
        st_rates = [float(s["pass_rate"]) * 100.0 for s in stages]
        st_ms = [float(s["mean_ms"]) for s in stages]
        y_pos = np.arange(len(st_labels))

        ax_l.barh(y_pos, [100.0] * len(st_labels), color="#E2E8F0", height=0.56, zorder=1)
        bar_colors = ["#0F766E" if r >= 90.0 else ("#B45309" if r >= 70.0 else "#B91C1C") for r in st_rates]
        ax_l.barh(y_pos, st_rates, color=bar_colors, height=0.56, zorder=2)
        ax_l.set_yticks(y_pos)
        ax_l.set_yticklabels(st_labels, fontsize=9.5)
        ax_l.invert_yaxis()
        ax_l.set_xlim(0, 128)
        ax_l.set_xlabel("Tỷ lệ đạt (%)", fontsize=9.8)
        ax_l.set_title("Hiệu suất 5 bước kiểm định", fontsize=11, pad=10, loc="left", fontweight="bold")
        for idx, (rate, ms) in enumerate(zip(st_rates, st_ms)):
            ax_l.text(
                min(rate + 2.0, 102.0),
                idx,
                f"{rate:.1f}% ({ms:.0f} ms)",
                va="center",
                ha="left",
                fontsize=8.6,
                color="#0F172A",
            )

        # Khung phải: 6 trục điểm có trọng số (đạt / trần điểm)
        ax_keys = list(AXIS_MAX_WEIGHTS.keys())
        ax_names = [AXIS_LABELS_VI.get(k, k) for k in ax_keys]
        max_vals = [float(axes_sum.get(k, {}).get("max", AXIS_MAX_WEIGHTS[k])) for k in ax_keys]
        mean_vals = [float(axes_sum.get(k, {}).get("mean", 0.0)) for k in ax_keys]
        y_ax = np.arange(len(ax_keys))

        ax_r.barh(y_ax, max_vals, color="#E2E8F0", height=0.56, zorder=1)
        ax_r.barh(y_ax, mean_vals, color="#1B365D", height=0.56, zorder=2)
        ax_r.set_yticks(y_ax)
        ax_r.set_yticklabels(ax_names, fontsize=9.5)
        ax_r.invert_yaxis()
        ax_r.set_xlim(0, max(max_vals) * 1.32)
        ax_r.set_xlabel("Điểm trung bình so với trần trục", fontsize=9.8)
        ax_r.set_title("Phân rã 6 trục chấm điểm (/100)", fontsize=11, pad=10, loc="left", fontweight="bold")
        for idx, (mv, mx) in enumerate(zip(mean_vals, max_vals)):
            pct = (mv / mx * 100.0) if mx > 0 else 0.0
            ax_r.text(
                mx + 0.55,
                idx,
                f"{mv:.2f}/{mx:.0f} ({pct:.0f}%)",
                va="center",
                ha="left",
                fontsize=8.6,
                color="#0F172A",
            )

        fig.tight_layout(pad=1.6)
        out_png.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(str(out_png), dpi=300, bbox_inches="tight", facecolor="white")
        plt.close(fig)


def _render_trial_stability_boxplot_png(summary: dict[str, Any], out_png: pathlib.Path) -> None:
    """Biểu đồ 2: Phân bố điểm đa lần thử (Boxplot + điểm rời từng lần thử) cho từng kịch bản."""
    scenarios = summary.get("scenarios", [])
    if not scenarios:
        return

    with matplotlib.rc_context(_configure_chart_rc()):
        fig_h = max(4.2, 0.58 * len(scenarios) + 1.5)
        fig, ax = plt.subplots(figsize=(11.2, fig_h))
        fig.patch.set_facecolor("white")

        labels = [
            f"{sc['scenario_id']}" if len(sc["title"]) > 40 else sc["title"]
            for sc in scenarios
        ]
        score_lists = [[float(t["total_score"]) for t in sc.get("trials", [])] for sc in scenarios]
        y_pos = np.arange(1, len(scenarios) + 1)

        ax.axvline(
            PASS_SCORE_THRESHOLD,
            color="#B45309",
            linestyle="--",
            linewidth=1.0,
            alpha=0.85,
            zorder=1,
        )
        ax.text(
            PASS_SCORE_THRESHOLD - 0.6,
            0.45,
            f"Ngưỡng đạt ({PASS_SCORE_THRESHOLD:.0f})",
            ha="right",
            va="top",
            fontsize=8.3,
            color="#B45309",
        )

        ax.boxplot(
            score_lists,
            positions=y_pos,
            orientation="horizontal",
            widths=0.42,
            patch_artist=True,
            showfliers=False,
            boxprops={"facecolor": "#DBEAFE", "edgecolor": "#1B365D", "linewidth": 1.0},
            medianprops={"color": "#0F172A", "linewidth": 1.6},
            whiskerprops={"color": "#64748B", "linewidth": 1.0},
            capprops={"color": "#64748B", "linewidth": 1.0},
        )

        rng = np.random.default_rng(7)
        for idx, (sc, vals) in enumerate(zip(scenarios, score_lists), start=1):
            jitter = rng.uniform(-0.12, 0.12, size=len(vals)) if len(vals) > 1 else np.zeros(len(vals))
            ax.scatter(
                vals,
                np.full(len(vals), idx, dtype=float) + jitter,
                color="#1B365D",
                s=22,
                alpha=0.85,
                edgecolors="white",
                linewidths=0.45,
                zorder=4,
            )
            ax.text(
                101.2,
                idx,
                f"$\\mu$={sc['mean_score']:.1f} $\\pm$ {sc['std_score']:.1f} (CV {sc['cv_percent']:.1f}%)",
                va="center",
                ha="left",
                fontsize=8.5,
                color="#0F172A",
            )

        min_seen = min((min(vs) for vs in score_lists if vs), default=60.0)
        x_lo = max(0.0, min(60.0, math.floor(min_seen / 10.0) * 10.0 - 5.0))
        ax.set_xlim(x_lo, 121.0)
        ax.set_ylim(0.3, len(scenarios) + 0.7)
        ax.set_yticks(y_pos)
        ax.set_yticklabels(labels, fontsize=9.2)
        ax.invert_yaxis()
        ax.set_xlabel("Điểm tổng hợp trên thang 100", fontsize=9.8)
        ax.set_title("Độ ổn định điểm qua các lần thử giả lập người dùng", fontsize=11.2, pad=10, loc="left", fontweight="bold")

        fig.tight_layout(pad=1.4)
        out_png.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(str(out_png), dpi=300, bbox_inches="tight", facecolor="white")
        plt.close(fig)


def _render_regression_regimes_grid_png(summary: dict[str, Any], out_png: pathlib.Path) -> None:
    """Biểu đồ 3: Lưới 2x4 hiển thị trực quan đủ 8 chế độ kiểm thử áp lực hồi quy thống kê."""
    regimes = summary.get("regression_regimes", [])
    if not regimes:
        return

    fb_styles = {
        "huber": ("#C05621", "--", "Huber"),
        "ransac": ("#B91C1C", ":", "RANSAC"),
        "ridge": ("#0F766E", "-.", "Ridge"),
    }

    with matplotlib.rc_context(_configure_chart_rc()):
        fig, axes = plt.subplots(2, 4, figsize=(14.4, 7.2))
        fig.patch.set_facecolor("white")
        flat_axes = axes.ravel()

        for idx, ax in enumerate(flat_axes):
            if idx >= len(regimes):
                ax.axis("off")
                continue

            reg = regimes[idx]
            x_pts = np.asarray(reg.get("x_plot", []), dtype=float)
            y_pts = np.asarray(reg.get("y_plot", []), dtype=float)
            cx = np.asarray(reg.get("ols_curve_x", []), dtype=float)
            cy = np.asarray(reg.get("ols_curve_y", []), dtype=float)
            ci_lo = reg.get("ci_low") or []
            ci_hi = reg.get("ci_high") or []

            if len(ci_lo) == len(cx) and len(ci_hi) == len(cx) and len(cx) > 0:
                ax.fill_between(
                    cx,
                    np.asarray(ci_lo, dtype=float),
                    np.asarray(ci_hi, dtype=float),
                    color="#93C5FD",
                    alpha=0.28,
                    zorder=1,
                )

            if len(cx) > 0 and len(cy) > 0:
                ax.plot(cx, cy, color="#1B365D", linewidth=1.6, zorder=2, label="OLS")

            fb_curves = reg.get("fallback_curves") or {}
            for fb_name, fb_y in fb_curves.items():
                if len(fb_y) == len(cx):
                    col, ls, lbl = fb_styles.get(fb_name, ("#475569", "--", fb_name))
                    ax.plot(cx, np.asarray(fb_y, dtype=float), color=col, linestyle=ls, linewidth=1.45, zorder=3, label=lbl)

            if len(x_pts) > 0 and len(y_pts) > 0:
                ax.scatter(
                    x_pts,
                    y_pts,
                    color="#0F172A",
                    s=18,
                    edgecolors="white",
                    linewidths=0.45,
                    zorder=4,
                )

            status_txt = "PASS" if reg.get("passed") else "FAIL"
            status_col = "#0F766E" if reg.get("passed") else "#B91C1C"
            short_title = reg.get("title", reg.get("regime_id", ""))
            ax.set_title(short_title, fontsize=9.0, pad=6, loc="left", fontweight="bold")

            r2_v = reg.get("r2")
            r2_s = f"{r2_v:.3f}" if isinstance(r2_v, (int, float)) else "NA"
            loo_v = reg.get("loocv_rmse")
            loo_s = f"{loo_v:.2g}" if isinstance(loo_v, (int, float)) else "None"
            fb_list = reg.get("fallbacks_triggered") or []
            fb_s = ",".join(fb_list) if fb_list else "none"

            ax.text(
                0.03,
                0.95,
                f"[{status_txt}] $R^2$={r2_s} | LOO={loo_s}\nfb: {fb_s}",
                transform=ax.transAxes,
                va="top",
                ha="left",
                fontsize=7.6,
                color=status_col,
                bbox={"boxstyle": "round,pad=0.22", "facecolor": "white", "edgecolor": "#CBD5E1", "alpha": 0.90},
            )
            ax.tick_params(labelsize=7.5)
            ax.margins(x=0.06, y=0.14)

            if fb_curves:
                ax.legend(loc="lower right", fontsize=7.0, frameon=True, framealpha=0.88, edgecolor="#E2E8F0")

        fig.suptitle(
            "Ma trận 8 chế độ kiểm thử áp lực hồi quy thống kê (OLS, 95% CI và Dự phòng tự động)",
            fontsize=12.0,
            fontweight="bold",
            y=1.01,
        )
        fig.tight_layout(pad=1.2)
        out_png.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(str(out_png), dpi=300, bbox_inches="tight", facecolor="white")
        plt.close(fig)


# ---------------------------------------------------------------------------
# Xuất báo cáo Markdown định lượng (BENCHMARK_REPORT.md)
# ---------------------------------------------------------------------------


def _build_markdown_report(summary: dict[str, Any]) -> str:
    """Dựng báo cáo tiếng Việt đầy đủ bảng số liệu đa lần thử, 6 trục điểm và 8 chế độ hồi quy."""
    ov = summary["overall"]
    cfg = summary["config"]
    lines: list[str] = [
        "# Báo cáo Kiểm định Đa tầng & Đánh giá Ổn định Thesis",
        "",
        f"- **Mã phiên chạy (`run_id`)**: `{summary['run_id']}`",
        f"- **Thời điểm tạo**: `{summary['created_at']}`",
        f"- **Cấu hình**: `trials={cfg['trials']}`, `seed={cfg['seed']}`, `only_builtin={cfg['only_builtin']}`, `with_pdf={cfg['with_pdf']}`, `anonymize={cfg['anonymize']}`",
        f"- **Thời gian thực thi**: `{ov['duration_sec']:.2f} giây`",
        "",
        "## 1. Chỉ số tổng quan đa lần thử",
        "",
        "| Chỉ số | Giá trị |",
        "| --- | ---: |",
        f"| Tổng số kịch bản (Chuẩn / Tự khám phá) | {ov['total_scenarios']} ({ov['builtin_scenarios_count']} / {ov['discovered_samples_count']}) |",
        f"| Tổng số lần thử thực thi | {ov['total_trials']} |",
        f"| Điểm trung bình ± Độ lệch chuẩn | {ov['mean_score']:.2f} ± {ov['std_score']:.2f} / 100 |",
        f"| Hệ số biến thiên (CV%) | {ov['cv_percent']:.2f}% |",
        f"| Biên độ Min / Max | {ov['min_score']:.2f} / {ov['max_score']:.2f} |",
        f"| Khoảng tin cậy 95% Bootstrap CI | [{ov['ci95_low']:.2f}, {ov['ci95_high']:.2f}] |",
        f"| Pass@1 (Trial 0 baseline) | {ov['pass_at_1'] * 100:.1f}% |",
        f"| Pass@k (ít nhất 1 lần thử đạt) | {ov['pass_at_k'] * 100:.1f}% |",
        f"| Tỷ lệ nhất quán toàn bộ K lần thử | {ov['all_trials_consistent_rate'] * 100:.1f}% |",
        f"| Tỷ lệ sạch 12 cổng `check_docx` | {ov['strict_check_docx_pass_rate'] * 100:.1f}% |",
        f"| Chế độ stress hồi quy đạt chuẩn | {ov.get('regression_regimes_passed', 0)} / {ov.get('regression_regimes_total', 8)} |",
        "",
        "## 2. Hiệu suất 5 bước kiểm định",
        "",
        "| Bước kiểm định | Tỷ lệ đạt | Thời gian TB (ms) | Ghi chú |",
        "| --- | ---: | ---: | --- |",
    ]

    for st in summary.get("stages", []):
        lines.append(
            f"| {st['label']} | {st['pass_rate'] * 100:.1f}% | {st['mean_ms']:.1f} | {st['notes']} |"
        )

    lines.extend(
        [
            "",
            "## 3. Phân rã 6 trục chấm điểm có trọng số (/100)",
            "",
            "| Trục chấm điểm | Trần điểm | Điểm TB đạt | Tỷ lệ hoàn thành |",
            "| --- | ---: | ---: | ---: |",
        ]
    )
    for ax_id, ax_val in summary.get("axes_summary", {}).items():
        mx = float(ax_val["max"])
        mn = float(ax_val["mean"])
        pct = (mn / mx * 100.0) if mx > 0 else 0.0
        lines.append(f"| {AXIS_LABELS_VI.get(ax_id, ax_id)} (`{ax_id}`) | {mx:.0f} | {mn:.2f} | {pct:.1f}% |")

    lines.extend(
        [
            "",
            "## 4. Kết quả đa lần thử theo từng kịch bản",
            "",
            "| Kịch bản | Nguồn | Thể loại kỳ vọng | Điểm TB ± SD | CV% | Min / Max | Tỷ lệ đạt | Sạch 12 cổng |",
            "| --- | --- | --- | ---: | ---: | ---: | ---: | ---: |",
        ]
    )
    for sc_item in summary.get("scenarios", []):
        lines.append(
            f"| {sc_item['title']} | `{sc_item['source_label']}` | `{sc_item['expected_genre']}` "
            f"| {sc_item['mean_score']:.2f} ± {sc_item['std_score']:.2f} | {sc_item['cv_percent']:.2f}% "
            f"| {sc_item['min_score']:.1f} / {sc_item['max_score']:.1f} "
            f"| {sc_item['pass_rate'] * 100:.1f}% | {sc_item['strict_pass_rate'] * 100:.1f}% |"
        )

    lines.extend(
        [
            "",
            "## 5. Kết quả 8 chế độ kiểm thử áp lực hồi quy thống kê",
            "",
            "| Chế độ | n | Bậc | $R^2$ | RMSE | LOOCV RMSE | Sai số LOOCV | Max Cook's D | Max VIF | Dự phòng kích hoạt | Kỳ vọng | Trạng thái |",
            "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- | --- | --- |",
        ]
    )
    for reg in summary.get("regression_regimes", []):
        r2_s = f"{reg['r2']:.4f}" if reg["r2"] is not None else "NA"
        rmse_s = f"{reg['rmse']:.4g}" if reg["rmse"] is not None else "NA"
        loo_s = f"{reg['loocv_rmse']:.4g}" if reg["loocv_rmse"] is not None else "None"
        diff_s = f"{reg['loocv_exact_diff']:.2e}" if reg["loocv_exact_diff"] is not None else "NA"
        ck_s = f"{reg['max_cooks_d']:.3f}" if reg["max_cooks_d"] is not None else "NA"
        vif_s = f"{reg['max_vif']:.2f}" if reg["max_vif"] is not None else "NA"
        fb_got = ", ".join(reg["fallbacks_triggered"]) if reg["fallbacks_triggered"] else "none"
        fb_exp = ", ".join(reg["expected_fallbacks"]) if reg["expected_fallbacks"] else "none"
        st_tag = "PASS" if reg["passed"] else "FAIL"
        lines.append(
            f"| `{reg['regime_id']}` | {reg['n']} | {reg['degree']} | {r2_s} | {rmse_s} | {loo_s} | {diff_s} "
            f"| {ck_s} | {vif_s} | `{fb_got}` | `{fb_exp}` | **{st_tag}** |"
        )

    bdiff = summary.get("baseline_diff")
    if isinstance(bdiff, dict):
        lines.extend(
            [
                "",
                f"## 6. Đối chiếu Baseline: {bdiff.get('tag', '[STABLE]')}",
                "",
                f"- Chênh lệch điểm trung bình: `{bdiff.get('delta_mean', 0.0):+.2f}` "
                f"({bdiff.get('baseline_mean', 0.0):.2f} -> {bdiff.get('current_mean', 0.0):.2f})",
                f"- Chênh lệch Pass@k: `{bdiff.get('delta_pass_at_k', 0.0) * 100:+.1f}%`",
            ]
        )
        for msg in bdiff.get("regressions", []):
            lines.append(f"- [REGRESSED] {msg}")
        for msg in bdiff.get("improvements", []):
            lines.append(f"- [IMPROVED] {msg}")

    lines.extend(
        [
            "",
            "## Biểu đồ đi kèm (300 DPI STIX)",
            "",
            "- `charts/stage_waterfall_and_axes.png`",
            "- `charts/trial_stability_boxplot.png`",
            "- `charts/regression_regimes_grid.png`",
            "",
        ]
    )
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Hàm điều phối chính `run_evaluation_suite`
# ---------------------------------------------------------------------------


def _wrap_discovered_sample_as_scenario(sample: dict[str, Any]) -> dict[str, Any]:
    """Chuyển một tệp mẫu khám phá từ ổ đĩa thành đối tượng kịch bản để đưa vào 5 bước kiểm định."""
    sid = str(sample["sample_id"])
    label = str(sample["display_label"])
    inferred = str(sample.get("inferred_genre", "auto"))
    return {
        "scenario_id": sid,
        "title": f"Mẫu tài liệu khám phá ({label})",
        "source_kind": "discovered",
        "source_label": label,
        "internal_path": sample["path"],
        "expected_genre": "auto",
        "recommended_profile": "B" if inferred in ("lab_report", "network_exam", "exam_answer_sheet") else "A",
        "citation_style": "apa7",
        "blueprint_id": None,
        "source_domain": None,
        "source_query": f"{inferred} academic research analysis",
        "needs_geometry_plot": None,
        "query": f"phân tích cấu trúc nội dung rubric yêu cầu định dạng {label}",
        "base_user_prompt": (
            f"Hãy đọc kỹ tài liệu mẫu {label}, đánh giá độ tin cậy đầu vào và hoàn thiện tệp DOCX chuẩn xác, "
            "vượt qua toàn bộ 12 cổng pre-flight check_docx."
        ),
        "prompt_document": sample.get("preview", ""),
        "latex_samples": [r"\hat{y} = b_0 + b_1 x"],
        "math_payload": {
            "kind": "regression",
            "x_reg": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
            "y_reg": [2.2, 4.1, 6.0, 8.2, 9.9, 12.1, 14.0, 16.1],
        },
    }


def run_evaluation_suite(
    scan_dirs: list[str] | None = None,
    trials: int = 5,
    with_pdf: bool = False,
    out_dir: str = "./output/eval_runs/latest",
    baseline_path: str | None = None,
    save_baseline_path: str | None = None,
    seed: int = 42,
    only_builtin: bool = False,
    anonymize: bool = True,
) -> dict[str, Any]:
    """Chạy toàn bộ bộ kiểm định đa tầng, ghi summary.json, BENCHMARK_REPORT.md, 3 PNG và dashboard.html."""
    started = time.perf_counter()
    num_trials = max(1, int(trials))
    out_path = pathlib.Path(out_dir).resolve()
    out_path.mkdir(parents=True, exist_ok=True)
    charts_dir = out_path / "charts"
    charts_dir.mkdir(parents=True, exist_ok=True)

    cliches = cdx.load_cliches_from_style_doc(REFERENCES_DIR / "style_de_ai.md")

    # 1. Tập hợp kịch bản chuẩn và (tùy chọn) tài liệu mẫu khám phá cục bộ
    builtin_scenarios = build_builtin_scenarios()
    discovered_scenarios: list[dict[str, Any]] = []
    if not only_builtin and scan_dirs:
        raw_discovered = discover_sample_corpus(scan_dirs=scan_dirs, max_files=20, anonymize=anonymize)
        discovered_scenarios = [_wrap_discovered_sample_as_scenario(item) for item in raw_discovered]

    all_scenarios = builtin_scenarios + discovered_scenarios

    # 2. Chạy từng kịch bản qua K lần thử giả lập người dùng
    scenario_results: list[dict[str, Any]] = []
    for idx, sc_spec in enumerate(all_scenarios):
        sc_res = evaluate_scenario(
            scenario=sc_spec,
            num_trials=num_trials,
            seed=seed + idx * 17,
            cliches=cliches,
            with_pdf=bool(with_pdf and idx == 0),
            anonymize=anonymize,
        )
        scenario_results.append(sc_res)

    # 3. Chạy bộ kiểm thử áp lực 8 chế độ hồi quy thống kê
    regression_regimes = run_regression_stress_suite()

    # 4. Tổng hợp chỉ số toàn cục, 5 bước và 6 trục chấm điểm
    all_trial_scores: list[float] = []
    all_trial_passed: list[bool] = []
    all_trial_strict: list[bool] = []
    stage_buckets: dict[str, list[tuple[bool, float]]] = {sid: [] for sid, _ in STAGE_DEFINITIONS}
    axis_buckets: dict[str, list[float]] = {aid: [] for aid in AXIS_MAX_WEIGHTS}

    for sc_res in scenario_results:
        for tr in sc_res["trials"]:
            all_trial_scores.append(float(tr["total_score"]))
            all_trial_passed.append(bool(tr["passed"]))
            all_trial_strict.append(int(tr["strict_issues_count"]) == 0)
            for st in tr["stages"]:
                sid = st["stage_id"]
                if sid in stage_buckets:
                    stage_buckets[sid].append((bool(st["passed"]), float(st["ms"])))
            for aid in AXIS_MAX_WEIGHTS:
                axis_buckets[aid].append(float(tr["axes"].get(aid, 0.0)))

    overall_stats = compute_stability_metrics(
        all_trial_scores,
        all_trial_passed,
        all_trial_strict,
        seed=seed,
    )

    n_sc = max(1, len(scenario_results))
    overall_pass_at_1 = round(sum(float(s["pass_at_1"]) for s in scenario_results) / n_sc, 4)
    overall_pass_at_k = round(sum(float(s["pass_at_k"]) for s in scenario_results) / n_sc, 4)
    overall_consistent_rate = round(
        sum(1.0 if s["all_trials_consistent"] else 0.0 for s in scenario_results) / n_sc, 4
    )
    regimes_passed = sum(1 for r in regression_regimes if r.get("passed"))

    stages_summary: list[dict[str, Any]] = []
    for sid, label in STAGE_DEFINITIONS:
        bucket = stage_buckets[sid]
        if bucket:
            p_rate = round(float(np.mean([1.0 if ok else 0.0 for ok, _ in bucket])), 4)
            mean_ms = round(float(np.mean([ms for _, ms in bucket])), 2)
        else:
            p_rate = 0.0
            mean_ms = 0.0
        stages_summary.append(
            {
                "stage_id": sid,
                "label": label,
                "pass_rate": p_rate,
                "mean_ms": mean_ms,
                "notes": STAGE_NOTES_VI.get(sid, ""),
            }
        )

    axes_summary: dict[str, dict[str, float]] = {}
    for aid, max_w in AXIS_MAX_WEIGHTS.items():
        vals = axis_buckets[aid]
        axes_summary[aid] = {
            "max": float(max_w),
            "mean": round(float(np.mean(vals)) if vals else 0.0, 2),
        }

    now_dt = datetime.now(timezone.utc)
    run_id = f"eval_{now_dt.strftime('%Y%m%d_%H%M%S')}_{os.getpid() % 10000:04d}"
    duration_sec = round(time.perf_counter() - started, 2)

    safe_scan_dirs = [
        anonymize_path_label(d) if anonymize else str(d)
        for d in (scan_dirs or [])
    ]
    safe_out_dir = anonymize_path_label(str(out_path)) if anonymize else str(out_path)

    charts_rel = {
        "stage_waterfall_and_axes": "charts/stage_waterfall_and_axes.png",
        "trial_stability_boxplot": "charts/trial_stability_boxplot.png",
        "regression_regimes_grid": "charts/regression_regimes_grid.png",
    }

    summary: dict[str, Any] = sanitize_json_finite(
        {
            "run_id": run_id,
            "created_at": now_dt.isoformat(timespec="seconds"),
            "config": {
                "scan_dirs": safe_scan_dirs,
                "trials": num_trials,
                "with_pdf": bool(with_pdf),
                "seed": int(seed),
                "only_builtin": bool(only_builtin),
                "anonymize": bool(anonymize),
                "out_dir": safe_out_dir,
            },
            "overall": {
                "total_scenarios": len(scenario_results),
                "discovered_samples_count": len(discovered_scenarios),
                "builtin_scenarios_count": len(builtin_scenarios),
                "total_trials": len(all_trial_scores),
                "mean_score": overall_stats["mean_score"],
                "std_score": overall_stats["std_score"],
                "cv_percent": overall_stats["cv_percent"],
                "min_score": overall_stats["min_score"],
                "max_score": overall_stats["max_score"],
                "ci95_low": overall_stats["ci95_low"],
                "ci95_high": overall_stats["ci95_high"],
                "pass_at_1": overall_pass_at_1,
                "pass_at_k": overall_pass_at_k,
                "all_trials_consistent_rate": overall_consistent_rate,
                "strict_check_docx_pass_rate": overall_stats["strict_pass_rate"],
                "regression_regimes_passed": regimes_passed,
                "regression_regimes_total": len(regression_regimes),
                "duration_sec": duration_sec,
            },
            "stages": stages_summary,
            "axes_summary": axes_summary,
            "scenarios": scenario_results,
            "regression_regimes": regression_regimes,
            "baseline_diff": None,
            "charts": charts_rel,
        }
    )

    if baseline_path:
        summary["baseline_diff"] = compare_with_baseline(summary, baseline_path)

    # 5. Vẽ 3 biểu đồ PNG 300 DPI chuẩn STIX
    _render_stage_waterfall_and_axes_png(summary, out_path / charts_rel["stage_waterfall_and_axes"])
    _render_trial_stability_boxplot_png(summary, out_path / charts_rel["trial_stability_boxplot"])
    _render_regression_regimes_grid_png(summary, out_path / charts_rel["regression_regimes_grid"])

    # 6. Ghi summary.json (bắt buộc allow_nan=False) và BENCHMARK_REPORT.md
    summary_json_text = json.dumps(summary, ensure_ascii=False, indent=2, allow_nan=False)
    (out_path / "summary.json").write_text(summary_json_text, encoding="utf-8")

    md_text = _build_markdown_report(summary)
    if anonymize:
        md_text = redact_pii_text(md_text)
    (out_path / "BENCHMARK_REPORT.md").write_text(md_text, encoding="utf-8")

    if save_baseline_path:
        save_bp = pathlib.Path(save_baseline_path).resolve()
        save_bp.parent.mkdir(parents=True, exist_ok=True)
        save_bp.write_text(summary_json_text, encoding="utf-8")

    # 7. Gọi lazy render_standalone_dashboard khi eval_lab/server.py đã sẵn sàng
    try:
        from eval_lab.server import render_standalone_dashboard

        html_doc = render_standalone_dashboard(summary)
        if isinstance(html_doc, str) and html_doc.strip():
            (out_path / "dashboard.html").write_text(html_doc, encoding="utf-8")
    except ImportError:
        pass
    except Exception:
        pass

    return summary


# ---------------------------------------------------------------------------
# Giao diện dòng lệnh (CLI)
# ---------------------------------------------------------------------------


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Chạy bộ kiểm định đa tầng, giả lập người dùng đa lần thử, 8 chế độ stress hồi quy "
            "và xuất báo cáo định lượng cho Thesis."
        )
    )
    parser.add_argument(
        "--scan-dir",
        "--scan-dirs",
        dest="scan_dir",
        action="extend",
        nargs="+",
        default=None,
        help="Thư mục quét tài liệu mẫu cục bộ (tối đa 2 cấp, tự lọc PII; có thể truyền nhiều lần).",
    )
    parser.add_argument(
        "--trials",
        type=int,
        default=5,
        help="Số lần thử giả lập cho mỗi kịch bản (mặc định: 5).",
    )
    parser.add_argument(
        "--with-pdf",
        action="store_true",
        help="Bật xuất PDF qua Word COM và đối chiếu chéo DOCX <-> PDF trên trial đại diện.",
    )
    parser.add_argument(
        "--out-dir",
        "--out",
        dest="out_dir",
        default="./output/eval_runs/latest",
        help="Thư mục lưu summary.json, BENCHMARK_REPORT.md, biểu đồ và dashboard.html.",
    )
    parser.add_argument(
        "--baseline",
        default=None,
        help="Đường dẫn tệp summary.json baseline để phát hiện thoái lui.",
    )
    parser.add_argument(
        "--save-baseline",
        default=None,
        help="Lưu kết quả chạy hiện tại thành tệp baseline mới.",
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=42,
        help="Hạt giống ngẫu nhiên đảm bảo tái lập đa lần thử (mặc định: 42).",
    )
    parser.add_argument(
        "--only-builtin",
        action="store_true",
        help="Chỉ chạy 7 kịch bản học thuật chuẩn, bỏ qua quét thư mục ngoài.",
    )
    parser.add_argument(
        "--no-anonymize",
        action="store_true",
        help="Tắt chế độ ẩn danh tên tệp mẫu khám phá (mặc định luôn bật ẩn danh).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)

    summary = run_evaluation_suite(
        scan_dirs=args.scan_dir,
        trials=args.trials,
        with_pdf=args.with_pdf,
        out_dir=args.out_dir,
        baseline_path=args.baseline,
        save_baseline_path=args.save_baseline,
        seed=args.seed,
        only_builtin=args.only_builtin,
        anonymize=not args.no_anonymize,
    )
    ov = summary["overall"]
    print("=== THESIS EVALUATION LAB SUMMARY ===")
    print(f"Run ID       : {summary['run_id']}")
    print(f"Scenarios    : {ov['total_scenarios']} (builtin={ov['builtin_scenarios_count']}, discovered={ov['discovered_samples_count']})")
    print(f"Mean ± SD    : {ov['mean_score']:.2f} ± {ov['std_score']:.2f} (CV={ov['cv_percent']:.2f}%, 95% CI [{ov['ci95_low']:.2f}, {ov['ci95_high']:.2f}])")
    print(f"Pass@1 / @k  : {ov['pass_at_1'] * 100:.1f}% / {ov['pass_at_k'] * 100:.1f}% | 12-Gate Clean: {ov['strict_check_docx_pass_rate'] * 100:.1f}%")
    print(f"Regressions  : {ov['regression_regimes_passed']}/{ov['regression_regimes_total']} regimes PASS")
    if isinstance(summary.get("baseline_diff"), dict):
        print(f"Baseline     : {summary['baseline_diff'].get('tag')} (delta_mean={summary['baseline_diff'].get('delta_mean', 0.0):+.2f})")
    return 0


__all__ = [
    "AXIS_LABELS_VI",
    "main",
    "parse_args",
    "run_evaluation_suite",
]


if __name__ == "__main__":
    raise SystemExit(main())
