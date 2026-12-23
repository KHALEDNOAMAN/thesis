"""Động cơ Phân tích Văn phong AI, Stylometry & Bộ lọc Văn dịch Tiếng Việt (Dual-Lens).

Tổng hợp kỹ thuật định lượng giải thích được (interpretable) từ các repo mã nguồn mở:
- Tách bạch 2 thấu kính trung thực (Dual-Lens Forensics):
  1. `prose_only_ai_score` (0..100): Chỉ số văn phong thuần văn xuôi.
  2. `forensic_file_ai_score` (0..100): Bằng chứng pháp y cấp tệp nguồn (OOXML/PDF).
- Chuẩn hóa cửa sổ 400 từ (`windowed_stylometry`) chống thiên lệch độ dài tài liệu.
- Độ biến thiên Surprisal N-gram (`surprisal_cv`, Perplexity-lite dùng `numpy`/stdlib)
  + Sentence/Paragraph Burstiness + `MATTR(50)` + `Hapax Legomena`.
- Bộ quét 4 nhóm dấu hiệu văn AI & văn dịch tiếng Việt (cảm hứng từ
  `longhang2004/vietnamese-humanizer`, `cuongducle/viet-humanize`, `blader/humanizer`,
  ARS `writing_quality_check.md` và tortured phrases):
  1) Sáo ngữ LLM song ngữ (`ai_cliches`)
  2) Văn dịch & khung rập khuôn tiếng Việt (`translationese_vi`)
  3) Nhịp điệu & hình thức trình bày máy móc (`formatting_and_rhythm_tells`)
  4) Cụm từ máy móc / dịch ngô nghê (`tortured_phrases`, mức cảnh báo tham khảo)

Ranh giới đạo đức: Mục tiêu là nâng chất lượng tiếng Việt/tiếng Anh học thuật rõ ràng,
tự nhiên và trung thực — KHÔNG phục vụ thủ thuật lách kiểm tra; bảo toàn 100% số liệu,
trích dẫn, tên riêng, công thức và ý nghĩa phủ định.
"""
from __future__ import annotations

import math
import re
from collections import Counter
from typing import Any

from .ingest import (
    normalize_math_unicode,
    split_sentences_bilingual,
    unwrap_pdf_soft_lines,
)
from .plagiarism_engine import classify_risk, needleman_wunsch_similarity

# ---------------------------------------------------------------------------
# Trọng số 5 trục văn phong (cộng lại = 1.00) cho `prose_only_ai_score`
# ---------------------------------------------------------------------------

PROSE_WEIGHTS: dict[str, float] = {
    "burstiness_uniformity": 0.22,
    "surprisal_entropy_flatness": 0.16,
    "cliche_and_translationese": 0.30,
    "formatting_and_rhythm_tells": 0.20,
    "structural_rigidity": 0.12,
}

_PLACEHOLDER_RE = re.compile(r"\[(?:MATH|EQ|EQUATION|MATRIX|FORMULA|NUM|TABLE|FIGURE)\]", re.I)

# 1. Sáo ngữ LLM song ngữ EN/VI: (nhãn, trọng số, regex, gợi ý sửa)
CLICHE_PATTERNS: list[tuple[str, float, re.Pattern[str], str]] = [
    # Tiếng Việt
    ("đóng vai trò then chốt", 1.8, re.compile(r"đóng\s+vai\s+trò\s+(?:then\s+chốt|quan\s+trọng\s+bậc\s+nhất)", re.I | re.U), "Nêu thẳng cơ chế tác động cụ thể thay vì nói chung chung 'đóng vai trò then chốt'."),
    ("không thể phủ nhận", 1.7, re.compile(r"không\s+thể\s+phủ\s+nhận(?:\s+rằng)?", re.I | re.U), "Bỏ cụm rào đón và khẳng định trực tiếp bằng số liệu/dẫn chứng."),
    ("có thể thấy rõ ràng rằng", 1.6, re.compile(r"(?:có\s+thể\s+thấy|dễ\s+dàng\s+nhận\s+thấy)\s+(?:rõ\s+ràng\s+)?rằng", re.I | re.U), "Đi thẳng vào kết quả quan sát được (ví dụ: 'Kết quả bảng 1 cho thấy...')."),
    ("điều này khẳng định rằng", 1.6, re.compile(r"điều\s+này\s+khẳng\s+định\s+rằng", re.I | re.U), "Dùng diễn đạt gọn và đúng bậc bằng chứng hơn ('Kết quả này ủng hộ giả thuyết...')."),
    ("đáng chú ý là", 1.5, re.compile(r"đáng\s+chú\s+ý\s+là", re.I | re.U), "Bỏ 'Đáng chú ý là', đưa thẳng phát hiện chính lên đầu câu."),
    ("cần lưu ý rằng", 1.5, re.compile(r"(?:điều\s+quan\s+trọng\s+)?cần\s+lưu\s+ý\s+rằng", re.I | re.U), "Nêu thẳng điều kiện hoặc giới hạn cần lưu ý."),
    ("một cách toàn diện / chặt chẽ / hệ thống", 1.5, re.compile(r"một\s+cách\s+(?:toàn\s+diện|chặt\s+chẽ|hệ\s+thống|sâu\s+sắc|chi\s+tiết\s+và\s+chặt\s+chẽ)", re.I | re.U), "Thay trạng từ 'một cách ...' bằng hành động hoặc tiêu chí đo được cụ thể."),
    ("vô cùng quan trọng / mang tính nền tảng", 1.4, re.compile(r"(?:vô\s+cùng\s+quan\s+trọng|mang\s+tính\s+nền\s+tảng|tính\s+nhất\s+quán\s+hoàn\s+toàn)", re.I | re.U), "Giảm tính từ thổi phồng; giải thích rõ tầm quan trọng nằm ở đâu."),
    ("tổng kết lại / nhìn chung", 1.2, re.compile(r"(?:^|[.!?]\s+)(?:tổng\s+kết\s+lại|nhìn\s+chung)\s*,", re.I | re.U), "Tóm thẳng kết quả cốt lõi thay vì dùng từ mở đầu sáo mòn."),
    # Tiếng Anh
    ("delve / tapestry / realm", 1.9, re.compile(r"\b(?:delve(?:s|d|ing)?|tapestry|in\s+the\s+realm\s+of)\b", re.I), "Thay bằng động từ học thuật trực diện (examine, analyze, domain)."),
    ("pivotal / paramount / underscores", 1.7, re.compile(r"\b(?:pivotal|paramount|underscores?|meticulously|seamlessly|groundbreaking|cutting[\-\s]edge)\b", re.I), "Giảm tính từ phóng đại; chọn từ chính xác với mức bằng chứng."),
    ("it is worth/important noting", 1.7, re.compile(r"\bit\s+is\s+(?:worth|important)\s+(?:noting|to\s+note|mentioning)\b", re.I), "Xóa cụm rào đón và nêu trực tiếp mệnh đề chính."),
    ("furthermore / moreover / notably / crucially", 1.3, re.compile(r"\b(?:furthermore|moreover|notably|crucially)\b", re.I), "Hạn chế lạm dụng từ nối mở đầu đoạn; liên kết bằng mạch ý."),
    ("multifaceted / nuanced / intricate / comprehensive", 1.4, re.compile(r"\b(?:multifaceted|nuanced|intricate|comprehensive|holistic|synergy|cornerstone)\b", re.I), "Thay bằng mô tả cụ thể về các khía cạnh hoặc phạm vi nghiên cứu."),
]

# 2. Văn dịch & khung rập khuôn tiếng Việt (từ vietnamese-humanizer / viet-humanize / blader/humanizer)
TRANSLATIONESE_VI_PATTERNS: list[tuple[str, float, re.Pattern[str], str]] = [
    ("Khung đối lập 'Không chỉ ... mà còn ...'", 1.4, re.compile(r"không\s+chỉ\b[^.\n]{3,90}\bmà\s+còn\b", re.I | re.U), "Đổi cấu trúc dịch sát 'Not only ... but also ...' thành câu tiếng Việt gãy gọn hơn."),
    ("Mở bài lên gân 'Trong kỷ nguyên / bối cảnh hiện nay'", 1.8, re.compile(r"trong\s+(?:kỷ\s+nguyên|bối\s+cảnh)[^.,\n]{2,55}(?:hiện\s+nay|ngày\s+nay|4\.0|phát\s+triển\s+mạnh\s+mẽ|chuyển\s+đổi\s+số)", re.I | re.U), "Đi thẳng vào bài toán thực tế hoặc dữ liệu cụ thể thay vì mở bài khái quát hóa."),
    ("Câu kết đạo lý / hứa hẹn kiểu chatbot", 1.9, re.compile(r"(?:tương\s+lai\s+của[^.\n]{2,45}(?:hứa\s+hẹn|rộng\s+mở)|hy\s+vọng\s+(?:bài\s+viết|báo\s+cáo)\s+này\s+(?:sẽ\s+)?mang\s+lại|hãy\s+cùng\s+chờ\s+xem|hope\s+this\s+helps)", re.I | re.U), "Thay câu kết xã giao bằng nhận xét khách quan về phạm vi và hướng mở rộng."),
    ("Chuỗi từ nối mở đầu dày đặc", 1.2, re.compile(r"(?:^|\n)\s*(?:Hơn\s+thế\s+nữa|Bên\s+cạnh\s+đó|Ngoài\s+ra|Hơn\s+nữa)\s*,", re.I | re.U), "Dùng liên kết nội dung (nhắc lại khái niệm cuối đoạn trước) thay vì lặp từ nối đầu đoạn."),
    ("Cụm bị động dịch sát 'được thực hiện bởi'", 1.3, re.compile(r"được\s+(?:thực\s+hiện|tiến\s+hành|xây\s+dựng|phát\s+triển)\s+bởi\b", re.I | re.U), "Chuyển sang câu chủ động tự nhiên hơn trong tiếng Việt ('Nhóm thực hiện...', 'Thuật toán xử lý...')."),
    ("Cụm 'Một mặt ... mặt khác ...' lặp máy móc", 1.2, re.compile(r"một\s+mặt\b[^.\n]{4,100}\bmặt\s+khác\b", re.I | re.U), "Tách thành hai câu đối chiếu trực tiếp nếu dùng lặp nhiều lần."),
    ("Meta-commentary thừa ('Trong phần này chúng tôi sẽ...')", 1.3, re.compile(r"(?:trong\s+(?:phần|mục|đoạn)\s+này\s*,?\s*(?:chúng\s+tôi|bài\s+viết)\s+sẽ\s+(?:đi\s+sâu\s+)?(?:phân\s+tích|trình\s+bày|tìm\s+hiểu)|this\s+section\s+will\s+discuss|we\s+now\s+turn\s+our\s+attention\s+to)", re.I | re.U), "Bắt đầu trực tiếp vào nội dung phân tích thay vì tường thuật việc sắp viết."),
]

# 3. Cụm từ bị paraphrase máy ngô nghê (Tortured phrases — cảm hứng ARS #660, chỉ mang tính cảnh báo tham khảo)
TORTURED_PHRASE_PATTERNS: list[tuple[str, re.Pattern[str], str]] = [
    ("counterfeit intelligence / trí tuệ nhân tạo giả tạo", re.compile(r"\b(?:counterfeit\s+intelligence|profound\s+learning|arbitrary\s+woodland|flag\s+to\s+commotion)\b", re.I), "Kiểm tra lại thuật ngữ chuẩn (artificial intelligence, deep learning, random forest, signal-to-noise)."),
    ("rừng ngẫu nhiên cây / học sâu sắc", re.compile(r"(?:rừng\s+ngẫu\s+nhiên\s+cây\s+quyết\s+định|học\s+sâu\s+sắc|ý\s+nghĩa\s+thống\s+kê\s+sâu\s+sắc|tối\s+ưu\s+hóa\s+hóa)", re.I | re.U), "Dùng thuật ngữ chuyên ngành chuẩn tiếng Việt/tiếng Anh thay vì cụm dịch máy."),
]

# 4. Mẫu nhận diện cấu trúc & hình thức khuôn mẫu
_FORCED_TRIAD_RE = re.compile(
    r"\b[A-Za-zÀ-ỹ]{2,18}(?:\s+[A-Za-zÀ-ỹ]{2,14})?,\s+[A-Za-zÀ-ỹ]{2,18}(?:\s+[A-Za-zÀ-ỹ]{2,14})?\s+(?:và|and)\s+[A-Za-zÀ-ỹ]{2,18}(?:\s+[A-Za-zÀ-ỹ]{2,14})?\b",
    re.UNICODE,
)
_BOLD_COLON_BULLET_RE = re.compile(
    r"^(?:[•\-\*]\s*)?(?:\*\*)?[A-ZÀ-Ỹ][^\n:]{2,50}(?:\*\*)?:\s+\S+",
    re.UNICODE,
)
_INLINE_BG_WRAPPER_RE = re.compile(
    r"(?:kiến\s+thức\s+nền|background\s+knowledge)\s*\([^)\n]{3,140}\)\s*:",
    re.I | re.U,
)


def _clamp(val: float, lo: float = 0.0, hi: float = 100.0) -> float:
    return round(max(lo, min(hi, val)), 2)


def _prose_words(text: str) -> list[str]:
    cleaned = _PLACEHOLDER_RE.sub(" ", normalize_math_unicode(text or "")).lower()
    return re.findall(r"[^\W\d_][\w]*", cleaned, flags=re.UNICODE)


def _compute_mattr(tokens: list[str], window: int = 50) -> float:
    n = len(tokens)
    if n == 0:
        return 0.0
    if n <= window:
        return len(set(tokens)) / n
    counts: Counter[str] = Counter(tokens[:window])
    distinct = len(counts)
    total = distinct / window
    for i in range(window, n):
        out_t, in_t = tokens[i - window], tokens[i]
        counts[out_t] -= 1
        if counts[out_t] == 0:
            del counts[out_t]
            distinct -= 1
        if counts[in_t] == 0:
            distinct += 1
        counts[in_t] += 1
        total += distinct / window
    return total / (n - window + 1)


def _windowed_400_metrics(tokens: list[str]) -> dict[str, Any]:
    """Chuẩn hóa đo phong cách trên các cửa sổ 400 từ để triệt tiêu thiên lệch độ dài tài liệu."""
    if not tokens:
        return {"window_count": 0, "mean_ttr_400": 0.0, "std_ttr_400": 0.0, "mattr_50": 0.0, "hapax_ratio": 0.0}
    win = 400
    ttrs: list[float] = []
    if len(tokens) <= win:
        ttrs.append(len(set(tokens)) / len(tokens))
    else:
        step = 200
        for start in range(0, len(tokens) - win + 1, step):
            chunk = tokens[start : start + win]
            ttrs.append(len(set(chunk)) / win)
    mu = sum(ttrs) / len(ttrs)
    sd = math.sqrt(sum((v - mu) ** 2 for v in ttrs) / len(ttrs))
    freq = Counter(tokens)
    hapax = sum(1 for _, c in freq.items() if c == 1) / max(1, len(freq))
    return {
        "window_count": len(ttrs),
        "mean_ttr_400": round(mu, 4),
        "std_ttr_400": round(sd, 4),
        "mattr_50": round(_compute_mattr(tokens, 50), 4),
        "hapax_ratio": round(hapax, 4),
    }


def _score_burstiness(doc: dict[str, Any]) -> dict[str, Any]:
    """Trục 1: Độ đồng đều độ dài câu & đoạn (Burstiness)."""
    prose = doc.get("clean_prose") or doc.get("raw_text") or ""
    raw_sents = doc.get("sentences") or split_sentences_bilingual(prose)
    sents = [s for s in raw_sents if len(_prose_words(s)) >= 5]
    if len(sents) < 4:
        return {
            "score": 20.0,
            "label_vi": "Độ đồng đều nhịp câu (Burstiness)",
            "metrics": {"sentence_count": len(sents), "mean_sent_len": 0.0, "burstiness_cv": 0.0, "para_cv": 0.0},
            "evidence_vi": f"Chỉ có {len(sents)} câu văn xuôi đủ dài (>=5 từ); áp dụng điểm trung tính cho văn bản ngắn/nhiều công thức.",
        }

    lengths = [len(_prose_words(s)) for s in sents]
    mu = sum(lengths) / len(lengths)
    sd = math.sqrt(sum((x - mu) ** 2 for x in lengths) / len(lengths))
    cv = sd / mu if mu > 0 else 0.0
    deltas = [abs(lengths[i] - lengths[i - 1]) for i in range(1, len(lengths))]
    delta_ratio = (sum(deltas) / len(deltas)) / max(1.0, mu) if deltas else 0.0

    paras = unwrap_pdf_soft_lines(doc.get("paragraphs") or prose.splitlines())
    p_lens = [len(_prose_words(p)) for p in paras if len(_prose_words(p)) >= 8]
    if len(p_lens) >= 4:
        p_mu = sum(p_lens) / len(p_lens)
        p_sd = math.sqrt(sum((x - p_mu) ** 2 for x in p_lens) / len(p_lens))
        para_cv = p_sd / p_mu if p_mu > 0 else cv
    else:
        para_cv = cv

    sent_score = _clamp(100.0 - ((cv - 0.18) / 0.56) * 90.0, 5.0, 95.0)
    para_score = _clamp(100.0 - ((para_cv - 0.22) / 0.65) * 85.0, 5.0, 92.0)
    cadence_score = _clamp(100.0 - ((delta_ratio - 0.20) / 0.58) * 88.0, 5.0, 94.0)
    score = _clamp(0.60 * sent_score + 0.20 * para_score + 0.20 * cadence_score)

    return {
        "score": score,
        "label_vi": "Độ đồng đều nhịp câu (Burstiness)",
        "metrics": {
            "sentence_count": len(sents),
            "mean_sent_len": round(mu, 2),
            "std_sent_len": round(sd, 2),
            "burstiness_cv": round(cv, 3),
            "para_cv": round(para_cv, 3),
            "mean_delta_ratio": round(delta_ratio, 3),
        },
        "evidence_vi": (
            f"Trên {len(sents)} câu văn xuôi: trung bình {mu:.1f} từ/câu (SD = {sd:.1f}, CV = {cv:.2f}; CV đoạn = {para_cv:.2f})."
        ),
    }


def _score_surprisal_entropy(doc: dict[str, Any]) -> dict[str, Any]:
    """Trục 2: Độ phẳng Surprisal / Entropy chuyển tiếp N-gram (Perplexity-lite thuần Python).

    Đo độ bất ngờ thông tin `-log2 P(w_i | w_{i-1})` theo phân phối nội tại có làm mượt
    Laplace giữa các câu. Văn người viết có độ biến thiên surprisal (CV) và entropy từ cao hơn
    so với văn lặp khuôn mẫu.
    """
    prose = doc.get("clean_prose") or doc.get("raw_text") or ""
    tokens = _prose_words(prose)
    win_stats = _windowed_400_metrics(tokens)
    if len(tokens) < 40:
        return {
            "score": 18.0,
            "label_vi": "Entropy từ vựng & Độ phẳng Surprisal",
            "metrics": {**win_stats, "word_entropy_bits": 0.0, "surprisal_cv": 0.0},
            "evidence_vi": "Văn xuôi ngắn (< 40 từ), bỏ qua phạt entropy.",
        }

    # 1. Shannon Entropy chuẩn hóa (H / log2(V))
    freq = Counter(tokens)
    n_tok = len(tokens)
    v_size = max(2, len(freq))
    entropy = -sum((c / n_tok) * math.log2(c / n_tok) for c in freq.values())
    norm_entropy = entropy / math.log2(v_size)

    # 2. Surprisal theo bigram trên từng câu (làm mượt cộng +0.5)
    unigram = Counter(tokens)
    bigram = Counter(zip(tokens[:-1], tokens[1:]))
    sents = [s for s in (doc.get("sentences") or split_sentences_bilingual(prose)) if len(_prose_words(s)) >= 5]
    sent_surprisals: list[float] = []
    for s in sents:
        w = _prose_words(s)
        if len(w) < 4:
            continue
        vals = [
            -math.log2((bigram[(w[i - 1], w[i])] + 0.5) / (unigram[w[i - 1]] + 0.5 * v_size))
            for i in range(1, len(w))
        ]
        sent_surprisals.append(sum(vals) / len(vals))

    if len(sent_surprisals) >= 4:
        s_mu = sum(sent_surprisals) / len(sent_surprisals)
        s_sd = math.sqrt(sum((x - s_mu) ** 2 for x in sent_surprisals) / len(sent_surprisals))
        surprisal_cv = s_sd / s_mu if s_mu > 0 else 0.0
    else:
        surprisal_cv = 0.12

    # Trên văn bản ngắn (< 250 từ hoặc < 8 câu), phần lớn bigram chỉ xuất hiện 1 lần nên
    # surprisal nội tại giữa các câu gần như hằng số; khi đó dùng MATTR + Hapax để tránh phạt giả.
    mattr_score = _clamp((0.80 - win_stats["mattr_50"]) / 0.30 * 75.0, 5.0, 82.0)
    hapax_score = _clamp((0.72 - win_stats["hapax_ratio"]) / 0.38 * 70.0, 5.0, 80.0)
    if len(tokens) >= 250 and len(sent_surprisals) >= 8:
        flat_score = _clamp(100.0 - ((surprisal_cv - 0.025) / 0.11) * 85.0, 8.0, 88.0)
        score = _clamp(0.50 * flat_score + 0.30 * mattr_score + 0.20 * hapax_score)
    else:
        score = _clamp(0.60 * mattr_score + 0.40 * hapax_score)

    return {
        "score": score,
        "label_vi": "Entropy từ vựng & Độ phẳng Surprisal",
        "metrics": {
            **win_stats,
            "word_entropy_bits": round(entropy, 3),
            "normalized_entropy": round(norm_entropy, 3),
            "surprisal_cv": round(surprisal_cv, 4),
        },
        "evidence_vi": (
            f"MATTR(50) = {win_stats['mattr_50']:.3f}, Hapax = {win_stats['hapax_ratio']:.1%}, "
            f"Entropy = {entropy:.2f} bits, Surprisal CV = {surprisal_cv:.3f} (qua {win_stats['window_count']} cửa sổ 400 từ)."
        ),
    }


def _score_cliches_and_translationese(
    doc: dict[str, Any],
) -> tuple[dict[str, Any], list[dict[str, Any]], list[dict[str, Any]]]:
    """Trục 3: Sáo ngữ LLM, văn dịch tiếng Việt và cụm từ dịch máy (tortured phrases)."""
    raw_text = doc.get("raw_text") or ""
    prose = doc.get("clean_prose") or raw_text
    norm = normalize_math_unicode(raw_text)
    word_cnt = max(1, len(_prose_words(prose)))

    flagged: list[dict[str, Any]] = []
    tortured_hits: list[dict[str, Any]] = []
    cliche_summary: list[str] = []
    translationese_summary: list[str] = []
    weighted_sum = 0.0
    distinct_types = 0

    for label, weight, pat, hint in CLICHE_PATTERNS:
        matches = list(pat.finditer(norm))
        if matches:
            distinct_types += 1
            weighted_sum += weight * len(matches)
            cliche_summary.append(f"{label} (×{len(matches)})")
            m0 = matches[0]
            ctx = norm[max(0, m0.start() - 45) : min(len(norm), m0.end() + 65)].replace("\n", " ").strip()
            flagged.append(
                {
                    "category": "ai_cliche",
                    "pattern": label,
                    "count": len(matches),
                    "excerpt": ctx,
                    "reason_vi": f"Cụm từ sáo ngữ phổ biến trong văn bản LLM ('{label}').",
                    "rewrite_hint_vi": hint,
                }
            )

    for label, weight, pat, hint in TRANSLATIONESE_VI_PATTERNS:
        matches = list(pat.finditer(norm))
        if matches:
            distinct_types += 1
            weighted_sum += weight * len(matches)
            translationese_summary.append(f"{label} (×{len(matches)})")
            m0 = matches[0]
            ctx = norm[max(0, m0.start() - 35) : min(len(norm), m0.end() + 75)].replace("\n", " ").strip()
            flagged.append(
                {
                    "category": "translationese_vi",
                    "pattern": label,
                    "count": len(matches),
                    "excerpt": ctx,
                    "reason_vi": f"Dấu hiệu văn dịch / khung câu rập khuôn ({label}).",
                    "rewrite_hint_vi": hint,
                }
            )

    for label, pat, hint in TORTURED_PHRASE_PATTERNS:
        matches = list(pat.finditer(norm))
        if matches:
            m0 = matches[0]
            ctx = norm[max(0, m0.start() - 35) : min(len(norm), m0.end() + 55)].replace("\n", " ").strip()
            tortured_hits.append(
                {
                    "category": "tortured_phrase_advisory",
                    "pattern": label,
                    "count": len(matches),
                    "excerpt": ctx,
                    "reason_vi": f"Cụm từ nghi vấn paraphrase/dịch máy ({label}); chỉ mang tính cảnh báo tham khảo.",
                    "rewrite_hint_vi": hint,
                }
            )

    # Dùng mẫu số min(word_cnt, 1200) cho tài liệu rất ngắn không bị phóng đại quá mức nhưng vẫn nhạy
    eff_words = max(120, word_cnt)
    weighted_per_1k = (weighted_sum / eff_words) * 1000.0
    score = _clamp(weighted_per_1k * 4.8 + min(30.0, distinct_types * 5.2), 0.0, 96.0)

    all_labels = (cliche_summary + translationese_summary)[:8]
    if all_labels:
        ev = f"Phát hiện {distinct_types} nhóm sáo ngữ/văn dịch ({weighted_per_1k:.1f} điểm trọng số/1.000 từ): {', '.join(all_labels)}."
    else:
        ev = "Không phát hiện sáo ngữ LLM hay cấu trúc văn dịch tiếng Việt nổi bật."

    sub = {
        "score": score,
        "label_vi": "Sáo ngữ AI & Văn dịch Tiếng Việt",
        "metrics": {
            "distinct_pattern_types": distinct_types,
            "weighted_hits_per_1k": round(weighted_per_1k, 2),
            "cliche_matches": cliche_summary[:10],
            "translationese_matches": translationese_summary[:10],
            "tortured_phrase_advisory_count": len(tortured_hits),
        },
        "evidence_vi": ev,
    }
    return sub, flagged, tortured_hits


def _score_formatting_and_rhythm(doc: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Trục 4: Dấu vết hình thức (em-dash, bộ ba máy móc, tường bullet nhãn hai chấm, toán Unicode trần)."""
    raw_text = doc.get("raw_text") or ""
    prose = doc.get("clean_prose") or raw_text
    omml_stats = doc.get("omml_stats") or {}
    eff_words = max(150, len(_prose_words(prose)))
    scale_1k = 1000.0 / eff_words

    em_dashes = raw_text.count("\u2014")
    en_dashes = len(re.findall(r"\s\u2013\s", raw_text))
    umath_prose = int(omml_stats.get("unicode_math_symbols_in_prose") or 0)
    lines = [ln.strip() for ln in raw_text.splitlines() if len(ln.strip()) >= 20]
    colon_lines = sum(1 for ln in lines if _BOLD_COLON_BULLET_RE.match(ln))
    colon_ratio = colon_lines / max(1, len(lines))
    triads = len(_FORCED_TRIAD_RE.findall(prose))
    triads_per_1k = triads * scale_1k
    bg_wrappers = len(_INLINE_BG_WRAPPER_RE.findall(raw_text))

    dash_score = _clamp(em_dashes * 7.5 + (em_dashes * scale_1k) * 8.0 + en_dashes * 4.0, 0.0, 95.0)
    colon_score = _clamp(colon_ratio * 135.0 + bg_wrappers * 16.0, 0.0, 95.0)
    triad_score = _clamp(max(0.0, (triads_per_1k - 3.0) * 8.5), 0.0, 75.0)
    umath_score = _clamp(min(85.0, (umath_prose * scale_1k) * 3.5), 0.0, 85.0)

    score = _clamp(0.38 * dash_score + 0.32 * colon_score + 0.15 * triad_score + 0.15 * umath_score)

    extra_flags: list[dict[str, Any]] = []
    if em_dashes >= 2:
        extra_flags.append(
            {
                "category": "formatting_tell",
                "pattern": "em_dash_overuse",
                "count": em_dashes,
                "excerpt": f"{em_dashes} dấu gạch ngang dài (—) trong văn bản.",
                "reason_vi": "Mật độ dấu em-dash (—) cao là đặc trưng rất dễ nhận biết của văn bản AI.",
                "rewrite_hint_vi": "Thay phần lớn dấu — bằng dấu phẩy, dấu ngoặc đơn hoặc tách thành câu độc lập.",
            }
        )
    if colon_lines >= 4 and colon_ratio >= 0.25:
        extra_flags.append(
            {
                "category": "formatting_tell",
                "pattern": "bold_colon_bullet_wall",
                "count": colon_lines,
                "excerpt": f"{colon_lines}/{len(lines)} dòng theo khuôn 'Nhãn: nội dung'.",
                "reason_vi": "Lặp quá nhiều dòng theo mẫu 'Nhãn: nội dung' tạo cảm giác liệt kê dàn ý AI.",
                "rewrite_hint_vi": "Gộp các ý liên quan thành đoạn văn học thuật mạch lạc (4–6 câu/đoạn).",
            }
        )

    sub = {
        "score": score,
        "label_vi": "Hình thức trình bày & Nhịp điệu khuôn mẫu",
        "metrics": {
            "em_dash_count": em_dashes,
            "spaced_en_dash_count": en_dashes,
            "colon_label_lines": colon_lines,
            "colon_label_ratio": round(colon_ratio, 3),
            "forced_triads_count": triads,
            "inline_bg_wrappers": bg_wrappers,
            "unicode_math_in_prose": umath_prose,
        },
        "evidence_vi": (
            f"Ghi nhận {em_dashes} dấu em-dash (—), {colon_lines}/{max(1, len(lines))} dòng 'Nhãn: nội dung' "
            f"({colon_ratio:.1%}), {triads} cụm liệt kê bộ ba và {umath_prose} ký hiệu toán Unicode trần."
        ),
    }
    return sub, extra_flags


def _score_structural_rigidity(doc: dict[str, Any]) -> dict[str, Any]:
    """Trục 5: Độ cứng nhắc lặp khung giữa các chương/bài tập."""
    sections = doc.get("sections") or {}
    if len(sections) < 3:
        return {
            "score": 15.0,
            "label_vi": "Độ cứng nhắc khuôn mẫu giữa các mục",
            "metrics": {"section_count": len(sections), "intra_block_similarity_pct": 0.0, "callout_sections": 0},
            "evidence_vi": f"Tài liệu có {len(sections)} phân đoạn chính, không đủ điều kiện kết luận lặp khung cơ khí.",
        }

    block_seqs = [
        [str(x).upper() for x in (sec.get("block_sequence") or [])[:40]]
        for sec in sections.values()
        if sec.get("block_sequence")
    ]
    callout_cnt = sum(1 for sec in sections.values() if sec.get("has_callout_box"))
    pair_sims: list[float] = []
    for i in range(len(block_seqs)):
        for j in range(i + 1, len(block_seqs)):
            pair_sims.append(needleman_wunsch_similarity(block_seqs[i], block_seqs[j]))
    avg_sim = sum(pair_sims) / len(pair_sims) if pair_sims else 35.0
    callout_ratio = callout_cnt / len(sections)

    sim_score = _clamp(((avg_sim - 40.0) / 48.0) * 90.0, 5.0, 92.0)
    callout_score = _clamp(callout_ratio * 90.0) if callout_ratio >= 0.7 else _clamp(callout_ratio * 25.0)
    score = _clamp(0.65 * sim_score + 0.35 * callout_score)

    return {
        "score": score,
        "label_vi": "Độ cứng nhắc khuôn mẫu giữa các mục",
        "metrics": {
            "section_count": len(sections),
            "intra_block_similarity_pct": round(avg_sim, 2),
            "callout_sections": callout_cnt,
        },
        "evidence_vi": (
            f"Độ tự tương đồng chuỗi khối giữa {len(sections)} mục đạt {avg_sim:.1f}%; "
            f"hộp callout xuất hiện ở {callout_cnt}/{len(sections)} mục."
        ),
    }


def analyze_ai_writing(doc: dict[str, Any]) -> dict[str, Any]:
    """Phân tích toàn diện văn phong AI, văn dịch tiếng Việt, pháp y tệp và gian lận chữ ẩn."""
    sub_burst = _score_burstiness(doc)
    sub_entropy = _score_surprisal_entropy(doc)
    sub_cliche, flagged_cliche, tortured = _score_cliches_and_translationese(doc)
    sub_format, flagged_format = _score_formatting_and_rhythm(doc)
    sub_rigid = _score_structural_rigidity(doc)

    prose_score = _clamp(
        PROSE_WEIGHTS["burstiness_uniformity"] * sub_burst["score"]
        + PROSE_WEIGHTS["surprisal_entropy_flatness"] * sub_entropy["score"]
        + PROSE_WEIGHTS["cliche_and_translationese"] * sub_cliche["score"]
        + PROSE_WEIGHTS["formatting_and_rhythm_tells"] * sub_format["score"]
        + PROSE_WEIGHTS["structural_rigidity"] * sub_rigid["score"]
    )
    # Khi sáo ngữ + văn dịch tiếng Việt rất dày đặc, giữ sàn phản ánh trung thực
    if sub_cliche["score"] >= 55.0:
        prose_score = _clamp(max(prose_score, 0.72 * sub_cliche["score"] + 0.28 * sub_format["score"]))

    fm = doc.get("forensic_metadata") or {}
    forensic_score = _clamp(float(fm.get("metadata_risk_score") or 0.0))
    evasion_alerts = list(doc.get("evasion_alerts") or [])

    file_type = str(doc.get("file_type") or "text").lower()
    if file_type == "docx":
        overall_ai = _clamp(0.70 * prose_score + 0.30 * forensic_score)
    elif file_type == "pdf":
        overall_ai = _clamp(0.85 * prose_score + 0.15 * forensic_score)
    else:
        overall_ai = prose_score

    flagged_passages = (flagged_cliche + flagged_format + tortured)[:25]

    return {
        "file_name": doc.get("file_name", "document"),
        "file_type": file_type,
        "language": doc.get("language", "vi"),
        "word_count": int(doc.get("word_count") or 0),
        "overall_ai_score": overall_ai,
        "prose_only_ai_score": prose_score,
        "forensic_file_ai_score": forensic_score,
        "risk_level": classify_risk(overall_ai),
        "prose_risk_level": classify_risk(prose_score),
        "forensic_risk_level": classify_risk(forensic_score),
        "evasion_cheat_detected": len(evasion_alerts) > 0,
        "evasion_alerts": evasion_alerts,
        "fairness_note_vi": (
            "Điểm số chỉ là tín hiệu chẩn đoán hỗ trợ biên tập (không phải bằng chứng kết luận nguồn gốc AI). "
            "Công thức toán, bảng số liệu và mã nguồn đã được tách khỏi văn xuôi để tránh phạt nhầm tài liệu STEM."
        ),
        "subscores": {
            "burstiness_uniformity": sub_burst,
            "surprisal_entropy_flatness": sub_entropy,
            "cliche_and_translationese": sub_cliche,
            "formatting_and_rhythm_tells": sub_format,
            "structural_rigidity": sub_rigid,
        },
        "forensic_flags": list(fm.get("flags") or []),
        "flagged_passages": flagged_passages,
    }
