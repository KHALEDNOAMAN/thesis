"""Hiệu chuẩn Giọng văn Tác giả 6 Chiều (Author Style Calibration).

Học hỏi cơ chế `Style Calibration` của `Imbad0202/academic-research-skills` và mở rộng
định lượng cho tiếng Việt/tiếng Anh trên tệp `.docx`, `.pdf`, `.md`, `.txt`:
1. Phân bố độ dài câu (`mean`, `std`, `cv`, nhịp ngắn-dài).
2. Phân bố kích thước đoạn văn (số câu/từ trung bình mỗi đoạn).
3. Từ nối, từ rào đón (hedging) và động từ dẫn nguồn ưa thích.
4. Phong cách tích hợp trích dẫn (tường thuật `Tác giả (Năm)` vs ngoặc đơn `(Tác giả, Năm)`).
5. Mật độ tính từ/trạng từ bổ nghĩa (tinh gọn vs diễn giải).
6. Mức chuyển giọng giữa các phần + thứ tự ưu tiên:
   `Quy ước ngành > Quy định khoa/tạp chí > Giọng văn cá nhân`.
"""
from __future__ import annotations

import argparse
import json
import math
import pathlib
import re
import sys
from collections import Counter
from typing import Any

SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from integrity.ingest import parse_document, parse_text_content, tokenize_words_unicode  # noqa: E402

_TRANSITION_LEXICON: tuple[str, ...] = (
    # Tiếng Việt học thuật tự nhiên
    "tuy nhiên", "ngược lại", "do đó", "vì vậy", "mặt khác", "đồng thời",
    "bên cạnh đó", "ngoài ra", "cụ thể là", "nói cách khác", "từ đó",
    # Tiếng Anh học thuật
    "however", "in contrast", "therefore", "consequently", "meanwhile",
    "nevertheless", "yet", "specifically", "thus", "accordingly",
)

_HEDGING_LEXICON: tuple[str, ...] = (
    "có thể", "dường như", "cho thấy xu hướng", "gợi ý rằng", "phần nào",
    "trong phạm vi", "tương đối", "có khả năng",
    "may", "might", "suggests", "indicates", "appears to", "tends to", "likely",
)

_REPORTING_VERBS: tuple[str, ...] = (
    "chỉ ra", "cho thấy", "khẳng định", "đề xuất", "nhận định", "chứng minh", "ghi nhận",
    "found", "showed", "demonstrated", "argued", "reported", "observed", "proposed", "noted",
)

_MODIFIER_MARKERS: tuple[str, ...] = (
    "rất", "khá", "đặc biệt", "cực kỳ", "hoàn toàn", "rõ rệt", "đáng kể", "trực tiếp",
    "very", "highly", "significantly", "substantially", "strongly", "notably", "clearly",
)

_PAREN_CITE_RE = re.compile(r"\([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\.\-\&\s]{1,50},\s*(?:19|20)\d{2}[a-z]?\)")
_NARRATIVE_CITE_RE = re.compile(r"\b[A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]{1,25}(?:\s+(?:et\s+al\.?|và\s+cộng\s+sự|&\s*[A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]+))?\s*\((?:19|20)\d{2}[a-z]?\)")


def _count_lexicon(text_low: str, items: tuple[str, ...]) -> Counter[str]:
    counts: Counter[str] = Counter()
    for term in items:
        hits = len(re.findall(rf"(?<!\w){re.escape(term)}(?!\w)", text_low, flags=re.UNICODE))
        if hits > 0:
            counts[term] += hits
    return counts


def _mean_std(vals: list[float]) -> tuple[float, float]:
    if not vals:
        return 0.0, 0.0
    mu = sum(vals) / len(vals)
    sd = math.sqrt(sum((v - mu) ** 2 for v in vals) / len(vals))
    return mu, sd


def extract_style_profile(
    sample_paths: list[str | pathlib.Path] | None = None,
    *,
    sample_texts: list[str] | None = None,
) -> dict[str, Any]:
    """Trích xuất hồ sơ giọng văn 6 chiều từ 1..N tài liệu mẫu của chính tác giả."""
    docs: list[dict[str, Any]] = []
    for sp in sample_paths or []:
        docs.append(parse_document(sp))
    for idx, txt in enumerate(sample_texts or [], start=1):
        docs.append(parse_text_content(txt, name=f"sample_{idx}.md"))

    if not docs:
        raise ValueError("Cần ít nhất 1 tệp hoặc đoạn văn mẫu để hiệu chuẩn giọng văn.")

    all_sent_lens: list[float] = []
    all_para_sent_counts: list[float] = []
    all_para_word_counts: list[float] = []
    trans_counter: Counter[str] = Counter()
    hedge_counter: Counter[str] = Counter()
    verb_counter: Counter[str] = Counter()
    mod_count = 0
    total_prose_words = 0
    paren_cites = 0
    narrative_cites = 0
    total_paras = 0
    langs: Counter[str] = Counter()
    section_means: list[float] = []

    for d in docs:
        langs[str(d.get("language") or "vi")] += 1
        prose = d.get("clean_prose") or d.get("raw_text") or ""
        prose_low = prose.lower()
        words = tokenize_words_unicode(prose)
        total_prose_words += len(words)

        for sent in d.get("sentences") or []:
            wl = len(tokenize_words_unicode(sent))
            if wl >= 3:
                all_sent_lens.append(float(wl))

        paras = [p for p in (d.get("paragraphs") or prose.splitlines()) if len(tokenize_words_unicode(p)) >= 8]
        total_paras += len(paras)
        for p in paras:
            p_words = len(tokenize_words_unicode(p))
            p_sents = max(1, len(re.findall(r"[.!?]+", p)))
            all_para_word_counts.append(float(p_words))
            all_para_sent_counts.append(float(p_sents))

        trans_counter.update(_count_lexicon(prose_low, _TRANSITION_LEXICON))
        hedge_counter.update(_count_lexicon(prose_low, _HEDGING_LEXICON))
        verb_counter.update(_count_lexicon(prose_low, _REPORTING_VERBS))
        mod_count += sum(_count_lexicon(prose_low, _MODIFIER_MARKERS).values())

        paren_cites += len(_PAREN_CITE_RE.findall(prose))
        narrative_cites += len(_NARRATIVE_CITE_RE.findall(prose))

        for sec in (d.get("sections") or {}).values():
            slens = [len(tokenize_words_unicode(s)) for s in (sec.get("sentences") or []) if len(tokenize_words_unicode(s)) >= 3]
            if slens:
                section_means.append(sum(slens) / len(slens))

    s_mean, s_std = _mean_std(all_sent_lens)
    s_cv = (s_std / s_mean) if s_mean > 0 else 0.0
    p_s_mean, p_s_std = _mean_std(all_para_sent_counts)
    p_w_mean, _ = _mean_std(all_para_word_counts)

    total_cites = paren_cites + narrative_cites
    narrative_ratio = (narrative_cites / total_cites) if total_cites > 0 else 0.0
    cite_density = (total_cites / total_paras) if total_paras > 0 else 0.0
    mod_per_1k = (mod_count / max(1, total_prose_words)) * 1000.0
    _, sec_shift_sd = _mean_std(section_means)

    rhythm_label = (
        "linh hoạt (xen kẽ câu ngắn nhấn ý và câu phân tích dài)"
        if s_cv >= 0.42
        else ("vừa phải" if s_cv >= 0.28 else "đều nhịp (nên tạo thêm câu ngắn chốt ý)")
    )
    modifier_label = (
        "tinh gọn (ít tính từ/trạng từ thừa)"
        if mod_per_1k < 8.0
        else ("cân bằng" if mod_per_1k < 18.0 else "diễn giải giàu tính từ")
    )
    register_shift_label = (
        "chuyển nhịp rõ giữa các mục"
        if sec_shift_sd >= 3.5
        else "ổn định đồng đều toàn bài"
    )

    warnings: list[str] = []
    if len(docs) < 3:
        warnings.append(
            f"Mới cung cấp {len(docs)} mẫu (khuyến nghị từ 3 mẫu trở lên để hồ sơ giọng văn ổn định hơn); áp dụng mềm."
        )

    return {
        "sample_count": len(docs),
        "sample_names": [d["file_name"] for d in docs],
        "dominant_language": langs.most_common(1)[0][0] if langs else "vi",
        "total_prose_words": total_prose_words,
        "priority_hierarchy": [
            "1. Quy ước ngành & chuẩn trích dẫn bắt buộc (ưu tiên cao nhất)",
            "2. Quy định định dạng của khoa/trường hoặc tạp chí mục tiêu",
            "3. Giọng văn cá nhân của tác giả (áp dụng mềm khi không xung đột mức 1 và 2)",
        ],
        "warnings": warnings,
        "dimensions": {
            "sentence_rhythm": {
                "mean_words": round(s_mean, 2),
                "std_words": round(s_std, 2),
                "cv": round(s_cv, 3),
                "description_vi": rhythm_label,
            },
            "paragraph_distribution": {
                "mean_sentences": round(p_s_mean, 2),
                "std_sentences": round(p_s_std, 2),
                "mean_words": round(p_w_mean, 1),
            },
            "vocabulary_preferences": {
                "preferred_transitions": [k for k, _ in trans_counter.most_common(6)],
                "preferred_hedging": [k for k, _ in hedge_counter.most_common(6)],
                "preferred_reporting_verbs": [k for k, _ in verb_counter.most_common(6)],
            },
            "citation_integration": {
                "total_citations_observed": total_cites,
                "narrative_ratio": round(narrative_ratio, 3),
                "parenthetical_ratio": round(1.0 - narrative_ratio, 3) if total_cites > 0 else 0.0,
                "citations_per_paragraph": round(cite_density, 2),
            },
            "modifier_style": {
                "modifiers_per_1k_words": round(mod_per_1k, 2),
                "label_vi": modifier_label,
            },
            "register_shifts": {
                "section_length_sd": round(sec_shift_sd, 2),
                "label_vi": register_shift_label,
            },
        },
    }


def compare_draft_to_profile(draft_path: str | pathlib.Path, profile: dict[str, Any]) -> dict[str, Any]:
    """So sánh bản thảo mới với hồ sơ giọng văn của tác giả để phát hiện lệch nhịp bất thường."""
    draft_profile = extract_style_profile([draft_path])
    base_sr = profile["dimensions"]["sentence_rhythm"]
    new_sr = draft_profile["dimensions"]["sentence_rhythm"]

    mean_diff = abs(new_sr["mean_words"] - base_sr["mean_words"])
    cv_diff = abs(new_sr["cv"] - base_sr["cv"])
    notes: list[str] = []
    if mean_diff > 6.0:
        notes.append(
            f"Độ dài câu trung bình lệch {mean_diff:.1f} từ so với giọng quen thuộc "
            f"(bản thảo {new_sr['mean_words']:.1f} vs mẫu {base_sr['mean_words']:.1f})."
        )
    if cv_diff > 0.18:
        notes.append(
            f"Độ biến thiên nhịp câu (CV) lệch {cv_diff:.2f} (bản thảo {new_sr['cv']:.2f} vs mẫu {base_sr['cv']:.2f})."
        )
    alignment = max(0.0, round(100.0 - mean_diff * 4.0 - cv_diff * 90.0, 2))
    return {
        "draft_file": pathlib.Path(draft_path).name,
        "voice_alignment_score": alignment,
        "draft_sentence_rhythm": new_sr,
        "baseline_sentence_rhythm": base_sr,
        "notes_vi": notes or ["Nhịp câu và độ dài đoạn của bản thảo khớp tốt với giọng văn mẫu."],
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(
        description="Hiệu chuẩn hồ sơ giọng văn 6 chiều từ các bài viết mẫu của tác giả."
    )
    parser.add_argument("--samples", nargs="+", required=True, help="1–5 tệp bài viết cũ (.docx, .pdf, .md, .txt).")
    parser.add_argument("--compare-draft", default=None, help="Tùy chọn: so sánh bản thảo mới với hồ sơ giọng văn vừa học.")
    parser.add_argument("--json-out", default=None, help="Đường dẫn lưu hồ sơ JSON.")
    args = parser.parse_args(argv)

    profile = extract_style_profile(args.samples)
    output: dict[str, Any] = {"style_profile": profile}
    if args.compare_draft:
        output["draft_comparison"] = compare_draft_to_profile(args.compare_draft, profile)

    rendered = json.dumps(output, ensure_ascii=False, indent=2, allow_nan=False)
    if args.json_out:
        out_p = pathlib.Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(rendered, encoding="utf-8")
        print(f"Đã lưu hồ sơ giọng văn tại: {out_p}")
    else:
        print(rendered)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
