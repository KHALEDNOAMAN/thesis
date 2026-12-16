"""
Gói Evaluation Lab của Thesis: khám phá tài liệu mẫu an toàn Windows,
giả lập người dùng đa lần thử, kiểm thử áp lực 8 chế độ hồi quy thống kê,
chấm điểm định lượng 6 trục (100 điểm) và phát hiện thoái lui baseline.
"""
from __future__ import annotations

from .cli import main as run_cli_main
from .cli import run_evaluation_suite
from .corpus_simulator import (
    anonymize_path_label,
    build_builtin_scenarios,
    build_regression_stress_regimes,
    discover_sample_corpus,
    generate_trial_perturbations,
    is_sensitive_filename,
    redact_pii_text,
)
from .pipeline_scorer import (
    AXIS_MAX_WEIGHTS,
    PASS_SCORE_THRESHOLD,
    STAGE_DEFINITIONS,
    compare_with_baseline,
    compute_stability_metrics,
    evaluate_scenario,
    evaluate_single_trial,
    run_regression_stress_suite,
    sanitize_json_finite,
)

__all__ = [
    "AXIS_MAX_WEIGHTS",
    "PASS_SCORE_THRESHOLD",
    "STAGE_DEFINITIONS",
    "anonymize_path_label",
    "build_builtin_scenarios",
    "build_regression_stress_regimes",
    "compare_with_baseline",
    "compute_stability_metrics",
    "discover_sample_corpus",
    "evaluate_scenario",
    "evaluate_single_trial",
    "generate_trial_perturbations",
    "is_sensitive_filename",
    "redact_pii_text",
    "run_cli_main",
    "run_evaluation_suite",
    "run_regression_stress_suite",
    "sanitize_json_finite",
]
