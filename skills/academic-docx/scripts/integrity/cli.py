"""Giao diện dòng lệnh (CLI) & Bộ xuất báo cáo Kiểm định Liêm chính Học thuật cho Thesis.

Hỗ trợ 3 chế độ thực thi linh hoạt:
1. Kiểm tra đơn tệp (`--target`): Phân tích văn phong AI / văn dịch tiếng Việt,
   giám định pháp y OOXML/PDF và quét thủ thuật gian lận chữ ẩn / homoglyph.
2. Đối chiếu đạo văn đôi (`--target` + `--compare` + tùy chọn `--whitelist`):
   Chạy kiểm định 7 tầng, truy vết đoạn trùng bằng Seed-and-Extend và trừ sạch
   phần biểu mẫu/đề bài hợp lệ trong whitelist.
3. Quét cả thư mục bài nộp (`--corpus-dir` + tùy chọn `--whitelist`):
   Sàng lọc MinHash + LSH rồi xuất ma trận trùng lặp và điểm AI cho toàn bộ thư mục.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import pathlib
import sys
from typing import Any

# Hỗ trợ chạy cả dạng `python scripts/integrity/cli.py` lẫn import dạng package `integrity.cli`
if __package__ in (None, ""):
    _SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
    if str(_SCRIPTS_DIR) not in sys.path:
        sys.path.insert(0, str(_SCRIPTS_DIR))
    from integrity.ai_detector import analyze_ai_writing
    from integrity.ingest import (
        SUPPORTED_EXTENSIONS,
        build_reference_whitelist,
        parse_document,
        parse_text_content,
    )
    from integrity.plagiarism_engine import compare_documents, scan_corpus
else:
    from .ai_detector import analyze_ai_writing
    from .ingest import (
        SUPPORTED_EXTENSIONS,
        build_reference_whitelist,
        parse_document,
        parse_text_content,
    )
    from .plagiarism_engine import compare_documents, scan_corpus


def _sanitize_finite(obj: Any) -> Any:
    """Bảo đảm mọi giá trị số xuất JSON đều hữu hạn (`allow_nan=False`)."""
    if obj is None or isinstance(obj, bool):
        return obj
    if isinstance(obj, float):
        return obj if math.isfinite(obj) else None
    if isinstance(obj, (int, str)):
        return obj
    if isinstance(obj, dict):
        return {str(k): _sanitize_finite(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_sanitize_finite(v) for v in obj]
    return str(obj)


def run_integrity_audit(
    *,
    target_path: str | None = None,
    target_text: str | None = None,
    compare_paths: list[str] | None = None,
    corpus_dir: str | None = None,
    whitelist_paths: list[str] | None = None,
) -> dict[str, Any]:
    """Điều phối chạy toàn trình kiểm định văn phong AI, pháp y tệp và đạo văn 7 tầng."""
    whitelist = build_reference_whitelist(whitelist_paths) if whitelist_paths else None
    report: dict[str, Any] = {
        "generated_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "whitelist_sources": whitelist["sources"] if whitelist else [],
        "target_audit": None,
        "comparisons": [],
        "corpus_scan": None,
    }

    target_doc: dict[str, Any] | None = None
    if target_path:
        target_doc = parse_document(target_path)
    elif target_text is not None:
        target_doc = parse_text_content(target_text, name="inline_submission.md")

    if target_doc is not None:
        report["target_audit"] = analyze_ai_writing(target_doc)
        if compare_paths:
            for cpath in compare_paths:
                other_doc = parse_document(cpath)
                report["comparisons"].append(compare_documents(target_doc, other_doc, whitelist=whitelist))
            report["comparisons"].sort(key=lambda c: c["overall_similarity_pct"], reverse=True)

    if corpus_dir:
        cdir = pathlib.Path(corpus_dir)
        if not cdir.is_dir():
            raise FileNotFoundError(f"Không tìm thấy thư mục corpus: {cdir}")
        corpus_docs: list[dict[str, Any]] = []
        corpus_ai: list[dict[str, Any]] = []
        for child in sorted(cdir.iterdir()):
            if child.is_file() and not child.name.startswith("~$") and child.suffix.lower() in SUPPORTED_EXTENSIONS:
                parsed = parse_document(child)
                corpus_docs.append(parsed)
                corpus_ai.append(analyze_ai_writing(parsed))
        scan_res = scan_corpus(corpus_docs, whitelist=whitelist)
        scan_res["documents_ai_summary"] = [
            {
                "file_name": a["file_name"],
                "prose_only_ai_score": a["prose_only_ai_score"],
                "forensic_file_ai_score": a["forensic_file_ai_score"],
                "overall_ai_score": a["overall_ai_score"],
                "risk_level": a["risk_level"],
                "evasion_cheat_detected": a["evasion_cheat_detected"],
            }
            for a in corpus_ai
        ]
        report["corpus_scan"] = scan_res

    return _sanitize_finite(report)


def render_markdown_report(report: dict[str, Any]) -> str:
    """Kết xuất báo cáo kiểm định ngắn gọn, dễ đọc bằng tiếng Việt."""
    lines: list[str] = [
        "# Báo cáo Kiểm định Đạo văn, Văn phong AI & Pháp y Tài liệu",
        "",
        f"- **Thời điểm kiểm tra (UTC):** `{report.get('generated_at', '')}`",
    ]
    wl_sources = report.get("whitelist_sources") or []
    if wl_sources:
        wl_names = ", ".join(f"`{s['name']}` ({s['shingle_5gram_count']} cụm 5 từ)" for s in wl_sources)
        lines.append(f"- **Nguồn Whitelist đã trừ trùng lặp hợp lệ:** {wl_names}")
    lines.append("")

    ta = report.get("target_audit")
    if isinstance(ta, dict):
        lines.extend(
            [
                f"## 1. Đánh giá Văn phong AI & Pháp y Tệp: `{ta['file_name']}`",
                "",
                "| Chỉ số kiểm định | Giá trị | Mức đánh giá |",
                "|---|---:|---|",
                f"| Điểm tổng hợp (`overall_ai_score`) | **{ta['overall_ai_score']:.2f} / 100** | `{ta['risk_level']}` |",
                f"| Văn phong thuần văn xuôi (`prose_only_ai_score`) | **{ta['prose_only_ai_score']:.2f} / 100** | `{ta['prose_risk_level']}` |",
                f"| Pháp y tệp nguồn (`forensic_file_ai_score`) | **{ta['forensic_file_ai_score']:.2f} / 100** | `{ta['forensic_risk_level']}` |",
                f"| Cảnh báo gian lận chữ ẩn / homoglyph | **{'CÓ' if ta['evasion_cheat_detected'] else 'KHÔNG'}** | `{len(ta.get('evasion_alerts') or [])} cảnh báo` |",
                "",
                f"> *Lưu ý công bằng:* {ta.get('fairness_note_vi', '')}",
                "",
                "### Phân rã 5 trục văn phong",
                "",
                "| Trục phân tích | Điểm | Bằng chứng định lượng |",
                "|---|---:|---|",
            ]
        )
        for sub in (ta.get("subscores") or {}).values():
            lines.append(f"| {sub['label_vi']} | {sub['score']:.1f} | {sub['evidence_vi']} |")
        lines.append("")

        ev_alerts = ta.get("evasion_alerts") or []
        if ev_alerts:
            lines.append("### Cảnh báo Thủ thuật Gian lận / Bất thường Ký tự")
            lines.append("")
            for al in ev_alerts:
                lines.append(f"- **[{al.get('severity', 'high').upper()}]** {al.get('detail_vi', '')}")
            lines.append("")

        flagged = ta.get("flagged_passages") or []
        if flagged:
            lines.append("### Các điểm nên biên tập lại để tiếng Việt/Anh tự nhiên hơn")
            lines.append("")
            for idx, item in enumerate(flagged[:12], start=1):
                lines.append(
                    f"{idx}. **`{item['pattern']}`** (×{item['count']}): {item['reason_vi']} "
                    f"→ *Gợi ý:* {item['rewrite_hint_vi']}"
                )
                if item.get("excerpt"):
                    lines.append(f"   - Trích đoạn: `{item['excerpt'][:140]}`")
            lines.append("")

    comps = report.get("comparisons") or []
    if comps:
        lines.extend(
            [
                "## 2. Kết quả Đối chiếu Đạo văn 7 Tầng",
                "",
                "| Tài liệu A | Tài liệu B | Xuyên ngôn ngữ | Tổng hợp (%) | Net 5-gram (%) | Winnowing (%) | TF-IDF (%) | Cấu trúc NW (%) | Khái niệm (%) | Mức rủi ro |",
                "|---|---|---|---:|---:|---:|---:|---:|---:|---|",
            ]
        )
        for c in comps:
            ly = c["layers"]
            lines.append(
                f"| `{c['doc_a']}` | `{c['doc_b']}` | {'Có' if c['is_cross_lingual'] else 'Không'} | "
                f"**{c['overall_similarity_pct']:.1f}** | {ly['net_jaccard_5gram_pct']:.1f} | "
                f"{ly['winnowing_fingerprint_pct']:.1f} | {ly['tfidf_cosine_pct']:.1f} | "
                f"{ly['structural_cadence_pct']:.1f} | {ly['cross_lingual_concept_pct']:.1f} | `{c['risk_level']}` |"
            )
        lines.append("")
        for c in comps:
            spans = c.get("aligned_spans") or []
            if spans:
                lines.append(f"### Đoạn trùng khớp nổi bật: `{c['doc_a']}` ↔ `{c['doc_b']}`")
                lines.append("")
                for sp in spans[:5]:
                    lines.append(f"- Khớp **{sp['word_length']} từ**: `\"{sp['excerpt_a']}\"`")
                lines.append("")

    cscan = report.get("corpus_scan")
    if isinstance(cscan, dict):
        lines.extend(
            [
                "## 3. Quét Thư mục Bài nộp (Corpus Scan)",
                "",
                f"- Tổng số tài liệu: **{cscan['document_count']}** | Số cặp kiểm định: **{cscan['pairs_evaluated']}** (`{cscan['screening_mode']}`)",
                f"- Mức trùng lặp cao nhất: **{cscan['max_similarity_pct']:.1f}%**",
                "",
            ]
        )

    return "\n".join(lines).strip() + "\n"


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Kiểm định đạo văn 7 tầng, quét văn AI/văn dịch tiếng Việt và giám định pháp y tài liệu."
    )
    parser.add_argument("--target", default=None, help="Tệp mục tiêu cần kiểm tra (.docx, .pdf, .md, .txt).")
    parser.add_argument("--compare", nargs="*", default=[], help="Một hoặc nhiều tệp đối chiếu đạo văn với --target.")
    parser.add_argument("--corpus-dir", default=None, help="Thư mục chứa nhiều bài nộp cần quét trùng lặp chéo.")
    parser.add_argument(
        "--whitelist",
        nargs="*",
        default=[],
        help="Tệp hoặc thư mục mẫu đề/biểu mẫu/rubric dùng làm whitelist trừ trùng lặp hợp lệ.",
    )
    parser.add_argument("--json-out", default=None, help="Đường dẫn xuất kết quả JSON (allow_nan=False).")
    parser.add_argument("--md-out", default=None, help="Đường dẫn xuất báo cáo Markdown tiếng Việt.")
    parser.add_argument("--strict", action="store_true", help="Trả mã lỗi 1 nếu vượt ngưỡng AI, đạo văn hoặc có gian lận chữ ẩn.")
    parser.add_argument("--max-prose-ai", type=float, default=35.0, help="Ngưỡng điểm prose_only_ai_score khi bật --strict (mặc định: 35).")
    parser.add_argument("--max-net-similarity", type=float, default=30.0, help="Ngưỡng trùng lặp phần trăm (%%) khi bật --strict (mặc định: 30).")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)
    if not args.target and not args.corpus_dir:
        print("Cần cung cấp ít nhất --target hoặc --corpus-dir.", file=sys.stderr)
        return 2

    report = run_integrity_audit(
        target_path=args.target,
        compare_paths=args.compare,
        corpus_dir=args.corpus_dir,
        whitelist_paths=args.whitelist,
    )
    md_text = render_markdown_report(report)

    if args.json_out:
        jp = pathlib.Path(args.json_out)
        jp.parent.mkdir(parents=True, exist_ok=True)
        jp.write_text(json.dumps(report, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
    if args.md_out:
        mp = pathlib.Path(args.md_out)
        mp.parent.mkdir(parents=True, exist_ok=True)
        mp.write_text(md_text, encoding="utf-8")
    else:
        print(md_text)

    if args.strict:
        failed = False
        ta = report.get("target_audit")
        if isinstance(ta, dict):
            if ta["prose_only_ai_score"] > args.max_prose_ai or ta["evasion_cheat_detected"]:
                failed = True
        for comp in report.get("comparisons") or []:
            if comp["overall_similarity_pct"] > args.max_net_similarity:
                failed = True
        cscan = report.get("corpus_scan")
        if isinstance(cscan, dict) and cscan["max_similarity_pct"] > args.max_net_similarity:
            failed = True
        if failed:
            return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
