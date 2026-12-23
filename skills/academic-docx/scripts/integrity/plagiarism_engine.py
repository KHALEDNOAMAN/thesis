"""Động cơ Kiểm định Đạo văn Học thuật 7 Tầng (Multi-Layer Plagiarism & Corpus Engine).

Tổng hợp và mở rộng thuật toán từ hệ sinh thái mã nguồn mở kiểm định học thuật:
- Tầng 1: Raw vs. Net 5-word & 25-char Shingles (có trừ Whitelist đề bài / biểu mẫu).
- Tầng 2: MOSS Winnowing Fingerprinting (Schleimer et al., SIGMOD 2003; k=5, w=4,
  rightmost minimum với băm xác định blake2b-64, 70% Dice + 30% Containment).
- Tầng 3: MinHash (128 hoán vị xác định) + LSH Banding (16 bands × 8 rows) giúp
  sàng lọc nhanh cặp ứng viên khi quét cả thư mục bài nộp (`scan_corpus`).
- Tầng 4: Seed-and-Extend Exact Span Aligner (lấy cảm hứng từ NoplagLabs/noplag-engine)
  truy vết chính xác từng đoạn văn trùng khớp song song giữa Tài liệu A và Tài liệu B.
- Tầng 5: Multi-Resolution TF-IDF Cosine (`word 1-2` + `phrase 2-3` + `char_wb 4-5`)
  có lọc stopwords song ngữ Việt/Anh và loại trừ các cụm thuộc Whitelist.
- Tầng 6: Structural Cadence Alignment bằng quy hoạch động Needleman-Wunsch trên
  chuỗi khối cấu trúc `[H, P, EQ, TBL, FIG, CODE, LIST]`.
- Tầng 7: Cross-Lingual EN↔VI Academic Concept & Discretionary Anchor Isomorphism
  (90+ khái niệm học thuật song ngữ trên 5 lĩnh vực: Toán/ĐSTT, Thống kê/Hồi quy,
  CNTT/Phần mềm/Mạng, Phương pháp NCKH/PRISMA, Kinh tế/Quản trị) để bắt đạo văn dịch thuật.
"""
from __future__ import annotations

import hashlib
import re
from collections import defaultdict
from typing import Any

from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from .ingest import (
    normalize_for_shingling,
    normalize_math_unicode,
    tokenize_words_unicode,
)

# ---------------------------------------------------------------------------
# Hằng số ngưỡng, trọng số và stopwords song ngữ Việt - Anh
# ---------------------------------------------------------------------------

RISK_THRESHOLDS: tuple[tuple[float, str], ...] = (
    (70.0, "critical"),
    (45.0, "high"),
    (22.0, "moderate"),
)

SAME_LANG_WEIGHTS: dict[str, float] = {
    "net_jaccard_5gram_pct": 0.24,
    "winnowing_fingerprint_pct": 0.26,
    "tfidf_cosine_pct": 0.22,
    "structural_cadence_pct": 0.13,
    "concept_and_anchor_pct": 0.15,
}

CROSS_LINGUAL_WEIGHTS: dict[str, float] = {
    "concept_and_anchor_pct": 0.48,
    "structural_cadence_pct": 0.30,
    "citation_anchor_pct": 0.22,
}

BILINGUAL_STOPWORDS: list[str] = sorted(
    {
        # Tiếng Việt
        "là", "và", "của", "các", "có", "được", "trong", "cho", "với", "từ", "theo",
        "tại", "trên", "dưới", "này", "đó", "như", "khi", "thì", "mà", "vì", "nên",
        "do", "để", "về", "một", "hai", "ba", "bốn", "năm", "ta", "chúng", "em",
        "nhóm", "bài", "câu", "bước", "sau", "trước", "những", "nhiều", "rất", "cũng",
        "đã", "đang", "sẽ", "không", "hay", "hoặc", "nếu", "vậy", "suy", "ra", "vào",
        "lại", "qua", "bằng", "cần", "phải", "tìm", "tính", "giải", "xét", "đặt",
        "biết", "thấy", "thu", "lập", "viết", "gọi", "kết", "luận", "đề", "lời",
        # Tiếng Anh
        "the", "and", "of", "to", "in", "is", "are", "for", "with", "that", "this",
        "from", "by", "on", "at", "as", "an", "be", "we", "have", "has", "it", "its",
        "or", "not", "if", "then", "thus", "hence", "so", "can", "all", "each", "both",
        "step", "part", "find", "solve", "given", "let", "since", "where", "which",
        "into", "using", "obtain", "get", "set", "therefore", "following", "above",
    }
)

# Tham số Needleman-Wunsch cho gióng hàng cấu trúc khối
NW_MATCH_SCORE = 2.0
NW_SOFT_MATCH_SCORE = 0.75
NW_MISMATCH_SCORE = -1.0
NW_GAP_PENALTY = -1.0
NW_SOFT_COMPATIBLE_PAIRS = {
    frozenset({"LIST", "P"}),
    frozenset({"TBL", "EQ"}),
    frozenset({"CODE", "TBL"}),
}

# Tham số MinHash + LSH xác định (128 hoán vị = 16 dải × 8 hàng, số nguyên tố lớn Mersenne 2^61 - 1)
_MINHASH_NUM_PERM = 128
_MINHASH_BANDS = 16
_MINHASH_ROWS = 8
_MERSENNE_PRIME = (1 << 61) - 1


def _build_minhash_params(num_perm: int = _MINHASH_NUM_PERM) -> list[tuple[int, int]]:
    """Sinh cố định các hệ số (a, b) cho hàm băm tuyến tính MinHash để tái lập 100%."""
    params: list[tuple[int, int]] = []
    for i in range(num_perm):
        seed_a = hashlib.blake2b(f"minhash_a_{i}".encode("utf-8"), digest_size=8).digest()
        seed_b = hashlib.blake2b(f"minhash_b_{i}".encode("utf-8"), digest_size=8).digest()
        a = (int.from_bytes(seed_a, "big") % (_MERSENNE_PRIME - 1)) + 1
        b = int.from_bytes(seed_b, "big") % _MERSENNE_PRIME
        params.append((a, b))
    return params


_MINHASH_PARAMS = _build_minhash_params(_MINHASH_NUM_PERM)

# ---------------------------------------------------------------------------
# Từ điển 90 khái niệm học thuật song ngữ EN <-> VI phủ 5 mảng chuyên ngành
# ---------------------------------------------------------------------------

BILINGUAL_ACADEMIC_CONCEPTS: list[tuple[str, tuple[str, ...], tuple[str, ...]]] = [
    # 1. Toán & Đại số tuyến tính
    ("GAUSSIAN_ELIMINATION", (r"gaussian\s+elimination", r"row\s+reduction"), (r"khử\s+gauss", r"phương\s+pháp\s+gauss")),
    ("GAUSS_JORDAN", (r"gauss[\-\–\—]jordan",), (r"gauss[\-\–\—]jordan",)),
    ("COFACTOR_EXPANSION", (r"cofactor\s+expansion", r"laplace\s+expansion"), (r"khai\s+triển\s+phần\s+bù", r"khai\s+triển\s+laplace")),
    ("DETERMINANT", (r"\bdeterminant\b", r"\bdet\s*\("), (r"định\s+thức", r"\bdet\s*\(")),
    ("INVERTIBLE_MATRIX", (r"\binvertible\b", r"\bnonsingular\b"), (r"khả\s+nghịch", r"không\s+suy\s+biến")),
    ("AUGMENTED_MATRIX", (r"augmented\s+matrix",), (r"ma\s+trận\s+mở\s+rộng",)),
    ("ROW_ECHELON", (r"row\s+echelon", r"\br?ref\b"), (r"bậc\s+thang", r"\br?ref\b")),
    ("MATRIX_RANK", (r"matrix\s+rank", r"\brank\s*\("), (r"hạng\s+(?:của\s+)?ma\s+trận", r"\brank\s*\(")),
    ("ROUCHE_CAPELLI", (r"rouch[eé][\-\–\—]capelli", r"kronecker[\-\–\—]capelli"), (r"rouch[eé][\-\–\—]capelli", r"kronecker[\-\–\—]capelli")),
    ("FREE_VARIABLE", (r"free\s+(?:variable|parameter)",), (r"(?:ẩn|biến|tham\s+số)\s+tự\s+do",)),
    ("LINEAR_INDEPENDENCE", (r"linearly\s+independent", r"linear\s+independence"), (r"độc\s+lập\s+tuyến\s+tính",)),
    ("VECTOR_BASIS", (r"\bbasis\b", r"spanning\s+set"), (r"cơ\s+sở", r"hệ\s+sinh")),
    ("DIMENSION", (r"\bdimension\b", r"\bdim\s*\("), (r"số\s+chiều", r"\bdim\s*\(")),
    ("EIGENVALUE", (r"\beigenvalue", r"characteristic\s+polynomial"), (r"trị\s+riêng", r"đa\s+thức\s+đặc\s+trưng")),
    ("EIGENVECTOR", (r"\beigenvector", r"\beigenspace\b"), (r"v[eé]c[\-\s]?t[oơ]\s+riêng", r"không\s+gian\s+riêng")),
    ("DIAGONALIZATION", (r"diagonaliz(?:able|ation)",), (r"chéo\s+hóa",)),
    ("GRAM_SCHMIDT", (r"gram[\-\–\—]schmidt", r"\borthonormal\b"), (r"gram[\-\–\—]schmidt", r"trực\s+chuẩn")),
    ("ORTHOGONAL_PROJ", (r"orthogonal\s+projection", r"inner\s+product"), (r"hình\s+chiếu\s+trực\s+giao", r"tích\s+vô\s+hướng")),
    ("TRANSITION_MATRIX", (r"transition\s+matrix", r"change[\-\s]of[\-\s]basis"), (r"ma\s+trận\s+chuyển\s+cơ\s+sở",)),
    ("KIRCHHOFF_OHM", (r"kirchhoff", r"ohm['’]?s\s+law"), (r"kirchhoff", r"định\s+luật\s+ohm")),
    # 2. Thống kê, Hồi quy & Phân tích Dữ liệu
    ("LEAST_SQUARES", (r"least[\-\s]squares", r"\bols\b"), (r"bình\s+phương\s+(?:tối\s+thiểu|bé\s+nhất)", r"\bols\b")),
    ("LINEAR_REGRESSION", (r"linear\s+regression", r"best[\-\s]fit\s+line"), (r"hồi\s+quy\s+tuyến\s+tính", r"đường\s+thẳng\s+khớp\s+nhất")),
    ("POLYNOMIAL_REG", (r"quadratic\s+model", r"polynomial\s+regression"), (r"hồi\s+quy\s+(?:đa\s+thức|bậc\s+hai)", r"parabol")),
    ("NORMAL_EQUATIONS", (r"normal\s+equations?",), (r"hệ\s+phương\s+trình\s+chuẩn", r"phương\s+trình\s+pháp\s+tuyến")),
    ("R_SQUARED", (r"coefficient\s+of\s+determination", r"adjusted\s+r", r"\br\^2\b"), (r"hệ\s+số\s+xác\s+định", r"r\^2\s+hiệu\s+chỉnh")),
    ("RESIDUAL_SSE", (r"sum\s+of\s+squared\s+errors?", r"\bsse\b", r"\brmse\b"), (r"tổng\s+bình\s+phương\s+(?:sai\s+số|phần\s+dư)", r"\bsse\b", r"\brmse\b")),
    ("EXTRAPOLATION", (r"extrapolat(?:ion|e|ing)",), (r"ngoại\s+suy",)),
    ("HYPOTHESIS_TEST", (r"null\s+hypothesis", r"p[\-\s]?value", r"statistically\s+significant"), (r"giả\s+thuyết\s+không", r"giá\s+trị\s+p", r"ý\s+nghĩa\s+thống\s+kê")),
    ("CONFIDENCE_INTERVAL", (r"confidence\s+interval", r"prediction\s+interval"), (r"khoảng\s+tin\s+cậy", r"khoảng\s+dự\s+báo")),
    ("ANOVA", (r"\banova\b", r"analysis\s+of\s+variance"), (r"\banova\b", r"phân\s+tích\s+phương\s+sai")),
    ("MULTICOLLINEARITY", (r"multicollinearity", r"variance\s+inflation\s+factor", r"\bvif\b"), (r"đa\s+cộng\s+tuyến", r"hệ\s+số\s+phóng\s+đại\s+phương\s+sai", r"\bvif\b")),
    ("HETEROSCEDASTICITY", (r"heteroscedastic", r"breusch[\-\–]pagan"), (r"phương\s+sai\s+sai\s+số\s+thay\s+đổi", r"breusch[\-\–]pagan")),
    ("AUTOCORRELATION", (r"autocorrelation", r"durbin[\-\–]watson"), (r"tự\s+tương\s+quan", r"durbin[\-\–]watson")),
    ("NORMALITY_TEST", (r"shapiro[\-\–]wilk", r"normal\s+distribution"), (r"shapiro[\-\–]wilk", r"phân\s+phối\s+chuẩn")),
    ("OUTLIER_COOKS", (r"cook['’]?s\s+distance", r"influential\s+outlier", r"huber\s+regression"), (r"khoảng\s+cách\s+cook", r"điểm\s+ngoại\s+lai", r"hồi\s+quy\s+bền\s+vững")),
    ("CROSS_VALIDATION", (r"cross[\-\s]validation", r"\bloocv\b", r"k[\-\s]fold"), (r"kiểm\s+định\s+chéo", r"\bloocv\b", r"k[\-\s]fold")),
    ("RIDGE_LASSO", (r"ridge\s+regression", r"regularization", r"\blasso\b"), (r"hồi\s+quy\s+ridge", r"điều\s+chuẩn", r"\blasso\b")),
    ("CORRELATION", (r"pearson\s+correlation", r"spearman"), (r"tương\s+quan\s+pearson", r"spearman")),
    # 3. CNTT, Phần mềm, CSDL, Mạng & Trí tuệ nhân tạo
    ("SOFTWARE_ARCH", (r"software\s+architecture", r"microservices?", r"mvc\s+pattern"), (r"kiến\s+trúc\s+phần\s+mềm", r"vi\s+dịch\s+vụ", r"mô\s+hình\s+mvc")),
    ("REQ_SRS", (r"functional\s+requirements?", r"non[\-\s]functional", r"use\s+case"), (r"yêu\s+cầu\s+chức\s+năng", r"phi\s+chức\s+năng", r"ca\s+sử\s+dụng")),
    ("DATABASE_ERD", (r"entity[\-\s]relationship", r"\berd\b", r"normalization", r"primary\s+key"), (r"thực\s+thể\s+liên\s+kết", r"\berd\b", r"chuẩn\s+hóa\s+cơ\s+sở\s+dữ\s+liệu", r"khóa\s+chính")),
    ("REST_API", (r"rest(?:ful)?\s+api", r"json\s+payload", r"http\s+status"), (r"giao\s+diện\s+lập\s+trình", r"rest(?:ful)?\s+api")),
    ("AUTH_SECURITY", (r"authentication", r"authorization", r"\bjwt\b", r"encryption"), (r"xác\s+thực", r"phân\s+quyền", r"mã\s+hóa")),
    ("UNIT_TESTING", (r"unit\s+test", r"integration\s+test", r"test\s+coverage"), (r"kiểm\s+thử\s+đơn\s+vị", r"kiểm\s+thử\s+tích\s+hợp", r"độ\s+phủ\s+kiểm\s+thử")),
    ("TIME_COMPLEXITY", (r"time\s+complexity", r"big[\-\s]o", r"space\s+complexity"), (r"độ\s+phức\s+tạp\s+thời\s+gian", r"độ\s+phức\s+tạp\s+không\s+gian")),
    ("SUBNETTING_VLSM", (r"\bvlsm\b", r"\bflsm\b", r"subnet\s+mask", r"\bcidr\b"), (r"\bvlsm\b", r"\bflsm\b", r"chia\s+mạng\s+con", r"mặt\s+nạ\s+mạng")),
    ("ROUTING_PROTO", (r"\bospf\b", r"\beigrp\b", r"\bripv2\b", r"routing\s+table"), (r"\bospf\b", r"\beigrp\b", r"bảng\s+định\s+tuyến", r"giao\s+thức\s+định\s+tuyến")),
    ("VLAN_ACL", (r"\bvlan\b", r"access\s+control\s+list", r"\bacl\b", r"\bnat\b"), (r"\bvlan\b", r"danh\s+sách\s+điều\s+khiển\s+truy\s+cập", r"\bacl\b")),
    ("MACHINE_LEARNING", (r"machine\s+learning", r"supervised\s+learning", r"overfitting"), (r"học\s+máy", r"học\s+có\s+giám\s+sát", r"quá\s+khớp")),
    ("DEEP_LEARNING", (r"neural\s+network", r"transformer", r"backpropagation"), (r"mạng\s+nơ[\-\s]ron", r"học\s+sâu", r"lan\s+truyền\s+ngược")),
    ("EVAL_METRICS_ML", (r"precision", r"\brecall\b", r"f1[\-\s]score", r"confusion\s+matrix"), (r"độ\s+chính\s+xác", r"độ\s+phủ", r"ma\s+trận\s+nhầm\s+lẫn", r"điểm\s+f1")),
    ("CLOUD_DEVOPS", (r"\bdocker\b", r"ci/cd", r"containerization"), (r"\bdocker\b", r"tích\s+hợp\s+liên\s+tục", r"triển\s+khai\s+tự\s+động")),
    # 4. Phương pháp Nghiên cứu Khoa học & Tổng quan Tài liệu
    ("RESEARCH_QUESTION", (r"research\s+question", r"research\s+gap", r"research\s+objective"), (r"câu\s+hỏi\s+nghiên\s+cứu", r"khoảng\s+trống\s+nghiên\s+cứu", r"mục\s+tiêu\s+nghiên\s+cứu")),
    ("PRISMA_REVIEW", (r"\bprisma\b", r"systematic\s+review", r"inclusion\s+criteria", r"exclusion\s+criteria"), (r"\bprisma\b", r"tổng\s+quan\s+hệ\s+thống", r"tiêu\s+chí\s+lựa\s+chọn", r"tiêu\s+chí\s+loại\s+trừ")),
    ("META_ANALYSIS", (r"meta[\-\s]analysis", r"effect\s+size", r"heterogeneity"), (r"phân\s+tích\s+tổng\s+hợp", r"kích\s+thước\s+ảnh\s+hưởng", r"tính\s+không\s+đồng\s+nhất")),
    ("RISK_OF_BIAS", (r"risk\s+of\s+bias", r"selection\s+bias", r"publication\s+bias"), (r"nguy\s+cơ\s+sai\s+lệch", r"sai\s+lệch\s+chọn\s+mẫu", r"sai\s+lệch\s+xuất\s+bản")),
    ("QUAL_QUANT", (r"qualitative", r"quantitative", r"mixed[\-\s]methods"), (r"định\s+tính", r"định\s+lượng", r"phương\s+pháp\s+hỗn\s+hợp")),
    ("SAMPLING_METHOD", (r"random\s+sampling", r"stratified\s+sampling", r"sample\s+size"), (r"chọn\s+mẫu\s+ngẫu\s+nhiên", r"chọn\s+mẫu\s+phân\s+tầng", r"kích\s+thước\s+mẫu")),
    ("RELIABILITY_ALPHA", (r"cronbach['’]?s\s+alpha", r"internal\s+consistency", r"validity"), (r"cronbach['’]?s\s+alpha", r"độ\s+tin\s+cậy", r"độ\s+giá\s+trị")),
    ("QUESTIONNAIRE", (r"likert\s+scale", r"questionnaire", r"survey\s+instrument"), (r"thang\s+đo\s+likert", r"bảng\s+câu\s+hỏi", r"khảo\s+sát\s+bảng\s+hỏi")),
    ("ETHICS_CONSENT", (r"informed\s+consent", r"ethical\s+approval", r"anonymization"), (r"chấp\s+thuận\s+tham\s+gia", r"đạo\s+đức\s+nghiên\s+cứu", r"ẩn\s+danh\s+hóa")),
    ("LIMITATIONS", (r"limitations?\s+of\s+(?:the|this)\s+study", r"future\s+work"), (r"hạn\s+chế\s+của\s+nghiên\s+cứu", r"hướng\s+phát\s+triển\s+tiếp\s+theo")),
    # 5. Kinh tế, Quản trị, Pháp luật & Xã hội học
    ("SWOT_PESTEL", (r"\bswot\b", r"\bpestel\b", r"porter['’]?s\s+five\s+forces"), (r"\bswot\b", r"\bpestel\b", r"năm\s+áp\s+lực\s+cạnh\s+tranh")),
    ("COMPETITIVE_ADV", (r"competitive\s+advantage", r"value\s+chain", r"market\s+share"), (r"lợi\s+thế\s+cạnh\s+tranh", r"chuỗi\s+giá\s+trị", r"thị\s+phần")),
    ("FINANCIAL_KPI", (r"return\s+on\s+investment", r"\broi\b", r"net\s+present\s+value", r"\bnpv\b"), (r"tỷ\s+suất\s+sinh\s+lời", r"\broi\b", r"giá\s+trị\s+hiện\s+tại\s+ròng", r"\bnpv\b")),
    ("SUPPLY_DEMAND", (r"supply\s+and\s+demand", r"price\s+elasticity", r"equilibrium"), (r"cung\s+và\s+cầu", r"độ\s+co\s+giãn", r"điểm\s+cân\s+bằng")),
    ("MACRO_ECON", (r"inflation", r"monetary\s+policy", r"fiscal\s+policy", r"\bgdp\b"), (r"lạm\s+phát", r"chính\s+sách\s+tiền\s+tệ", r"chính\s+sách\s+tài\s+khóa", r"\bgdp\b")),
    ("SUPPLY_CHAIN", (r"supply\s+chain", r"inventory\s+management", r"logistics"), (r"chuỗi\s+cung\s+ứng", r"quản\s+trị\s+tồn\s+kho", r"hậu\s+cần")),
    ("DIGITAL_TRANSFORM", (r"digital\s+transformation", r"e[\-\s]commerce", r"fintech"), (r"chuyển\s+đổi\s+số", r"thương\s+mại\s+điện\s+tử", r"công\s+nghệ\s+tài\s+chính")),
    ("SUSTAINABILITY_ESG", (r"sustainable\s+development", r"\besg\b", r"circular\s+economy"), (r"phát\s+triển\s+bền\s+vững", r"\besg\b", r"kinh\s+tế\s+tuần\s+hoàn")),
    ("LEGAL_COMPLIANCE", (r"legal\s+framework", r"regulatory\s+compliance", r"intellectual\s+property"), (r"khung\s+pháp\s+lý", r"tuân\s+thủ\s+pháp\s+luật", r"sở\s+hữu\s+trí\s+tuệ")),
    ("DIALECTICAL_METHOD", (r"dialectical\s+materialism", r"historical\s+materialism"), (r"chủ\s+nghĩa\s+duy\s+vật\s+biện\s+chứng", r"duy\s+vật\s+lịch\s+sử")),
    ("SOCIAL_POLICY", (r"social\s+welfare", r"income\s+inequality", r"public\s+policy"), (r"an\s+sinh\s+xã\s+hội", r"bất\s+bình\s+đẳng\s+thu\s+nhập", r"chính\s+sách\s+công")),
    ("STAKEHOLDER_ANALYSIS", (r"stakeholder", r"corporate\s+governance"), (r"các\s+bên\s+liên\s+quan", r"quản\s+trị\s+doanh\s+nghiệp")),
    ("CUSTOMER_BEHAVIOR", (r"consumer\s+behavior", r"customer\s+satisfaction", r"brand\s+loyalty"), (r"hành\s+vi\s+người\s+tiêu\s+dùng", r"sự\s+hài\s+lòng\s+khách\s+hàng", r"lòng\s+trung\s+thành\s+thương\s+hiệu")),
    ("RISK_MANAGEMENT", (r"risk\s+management", r"mitigation\s+strategy", r"sensitivity\s+analysis"), (r"quản\s+trị\s+rủi\s+ro", r"chiến\s+lược\s+giảm\s+thiểu", r"phân\s+tích\s+độ\s+nhạy")),
    # Bổ sung thêm khái niệm quy trình kỹ thuật & thực nghiệm
    ("ABLATION_STUDY", (r"ablation\s+study", r"baseline\s+model"), (r"thực\s+nghiệm\s+cắt\s+giảm", r"mô\s+hình\s+cơ\s+sở")),
    ("REPRODUCIBILITY", (r"reproducib(?:le|ility)", r"random\s+seed"), (r"khả\s+năng\s+tái\s+lập", r"hạt\s+giống\s+ngẫu\s+nhiên")),
    ("BENCHMARK_LATENCY", (r"throughput", r"latency", r"benchmark"), (r"thông\s+lượng", r"độ\s+trễ", r"đo\s+chuẩn\s+hiệu\s+năng")),
    ("OPTIMIZATION_LOSS", (r"objective\s+function", r"loss\s+function", r"gradient\s+descent"), (r"hàm\s+mục\s+tiêu", r"hàm\s+mất\s+mát", r"giảm\s+đạo\s+hàm")),
    ("CASE_STUDY_DESIGN", (r"case\s+study", r"empirical\s+evidence"), (r"nghiên\s+cứu\s+tình\s+huống", r"bằng\s+chứng\s+thực\s+nghiệm")),
    ("THEORETICAL_FRAME", (r"theoretical\s+framework", r"conceptual\s+model"), (r"khung\s+lý\s+thuyết", r"mô\s+hình\s+khái\s+niệm")),
    ("DATA_PREPROCESSING", (r"data\s+cleaning", r"missing\s+values?", r"feature\s+engineering"), (r"làm\s+sạch\s+dữ\s+liệu", r"giá\s+trị\s+khuyết", r"kỹ\s+thuật\s+đặc\s+trưng")),
    ("VISUALIZATION_CHART", (r"scatter\s+plot", r"residual\s+plot", r"boxplot"), (r"biểu\s+đồ\s+phân\s+tán", r"biểu\s+đồ\s+phần\s+dư", r"biểu\s+đồ\s+hộp")),
    ("TRAFFIC_NETWORK", (r"traffic\s+flow", r"flow\s+conservation", r"one[\-\s]way"), (r"lưu\s+lượng\s+giao\s+thông", r"bảo\s+toàn\s+lưu\s+lượng", r"đường\s+một\s+chiều")),
    ("VERIFICATION_CHECK", (r"consistency\s+check", r"cross[\-\s]verification"), (r"kiểm\s+chứng\s+chéo", r"kiểm\s+tra\s+tính\s+nhất\s+quán")),
]

_COMPILED_CONCEPTS: list[tuple[str, list[re.Pattern[str]]]] = [
    (cid, [re.compile(p, re.IGNORECASE | re.UNICODE) for p in (*en_pats, *vi_pats)])
    for cid, en_pats, vi_pats in BILINGUAL_ACADEMIC_CONCEPTS
]

_CITATION_ANCHOR_RE = re.compile(
    r"([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]{2,26})\s*(?:et\s+al\.?|và\s+cộng\s+sự|&\s*[A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]+)?\s*,?\s*\(?((?:19|20)\d{2})\)?",
    re.UNICODE,
)


def classify_risk(score: float) -> str:
    """Ánh xạ điểm rủi ro [0..100] sang nhãn low / moderate / high / critical."""
    for threshold, label in RISK_THRESHOLDS:
        if score >= threshold:
            return label
    return "low"


def _stable_hash64(text: str) -> int:
    """Hàm băm 64-bit xác định dùng blake2b (tránh salt ngẫu nhiên của built-in hash())."""
    return int.from_bytes(hashlib.blake2b(text.encode("utf-8"), digest_size=8).digest(), "big")


def _extract_word_shingles(tokens: list[str], k: int = 5) -> set[str]:
    if len(tokens) < k:
        return set()
    return {" ".join(tokens[i : i + k]) for i in range(len(tokens) - k + 1)}


def _extract_char_shingles(norm_text: str, k: int = 25) -> set[str]:
    if len(norm_text) < k:
        return set()
    return {norm_text[i : i + k] for i in range(len(norm_text) - k + 1)}


def _strip_whitelisted_tokens(tokens: list[str], wl_5grams: set[str], k: int = 5) -> list[str]:
    """Loại các token nằm trong ít nhất một 5-gram thuộc whitelist biểu mẫu/đề bài."""
    if not tokens or not wl_5grams or len(tokens) < k:
        return tokens
    masked = [False] * len(tokens)
    for i in range(len(tokens) - k + 1):
        if " ".join(tokens[i : i + k]) in wl_5grams:
            for j in range(i, i + k):
                masked[j] = True
    return [tok for tok, is_wl in zip(tokens, masked) if not is_wl]


# ---------------------------------------------------------------------------
# Tầng 2: MOSS Winnowing (Schleimer, Wilkerson & Aiken, 2003)
# ---------------------------------------------------------------------------


def winnow_fingerprints(
    tokens: list[str],
    k: int = 5,
    w: int = 4,
    whitelist_shingles: set[str] | None = None,
) -> dict[int, list[int]]:
    """Thuật toán MOSS Winnowing chọn giá trị băm nhỏ nhất cực phải trên cửa sổ trượt w."""
    if len(tokens) < k:
        return {}
    wl = whitelist_shingles or set()
    stream: list[tuple[int, int]] = []
    for i in range(len(tokens) - k + 1):
        sh = " ".join(tokens[i : i + k])
        if sh in wl:
            continue
        stream.append((i, _stable_hash64(sh)))
    if not stream:
        return {}

    fingerprints: dict[int, list[int]] = {}
    if len(stream) < w:
        best_idx = 0
        for idx in range(1, len(stream)):
            if stream[idx][1] <= stream[best_idx][1]:
                best_idx = idx
        pos, hval = stream[best_idx]
        fingerprints.setdefault(hval, []).append(pos)
        return fingerprints

    last_picked = -1
    for win_start in range(len(stream) - w + 1):
        min_idx = win_start
        min_hash = stream[win_start][1]
        for idx in range(win_start + 1, win_start + w):
            if stream[idx][1] <= min_hash:
                min_hash = stream[idx][1]
                min_idx = idx
        if min_idx != last_picked:
            last_picked = min_idx
            pos, hval = stream[min_idx]
            fingerprints.setdefault(hval, []).append(pos)
    return fingerprints


def _winnowing_similarity(fp_a: dict[int, list[int]], fp_b: dict[int, list[int]]) -> float:
    set_a, set_b = set(fp_a.keys()), set(fp_b.keys())
    if not set_a or not set_b:
        return 0.0
    inter = len(set_a & set_b)
    if inter == 0:
        return 0.0
    dice = (2.0 * inter) / (len(set_a) + len(set_b))
    containment = inter / min(len(set_a), len(set_b))
    return round(100.0 * (0.70 * dice + 0.30 * containment), 2)


# ---------------------------------------------------------------------------
# Tầng 3: MinHash (128 permutations) + LSH Banding (16 bands × 8 rows)
# ---------------------------------------------------------------------------


def compute_minhash_signature(shingles: set[str], num_perm: int = _MINHASH_NUM_PERM) -> tuple[int, ...]:
    """Tính chữ ký MinHash 128 chiều xác định từ tập shingle (xấp xỉ nhanh Jaccard)."""
    if not shingles:
        return tuple(_MERSENNE_PRIME for _ in range(num_perm))
    params = _MINHASH_PARAMS if num_perm == _MINHASH_NUM_PERM else _build_minhash_params(num_perm)
    hashes = [_stable_hash64(sh) % _MERSENNE_PRIME for sh in shingles]
    sig: list[int] = []
    for a, b in params:
        min_val = min((a * h + b) % _MERSENNE_PRIME for h in hashes)
        sig.append(min_val)
    return tuple(sig)


def minhash_jaccard_estimate(sig_a: tuple[int, ...], sig_b: tuple[int, ...]) -> float:
    """Ước lượng Jaccard từ 2 chữ ký MinHash (trả về % trong 0..100)."""
    if not sig_a or len(sig_a) != len(sig_b):
        return 0.0
    if all(v == _MERSENNE_PRIME for v in sig_a) or all(v == _MERSENNE_PRIME for v in sig_b):
        return 0.0
    matches = sum(1 for x, y in zip(sig_a, sig_b) if x == y)
    return round(100.0 * (matches / len(sig_a)), 2)


class LSHIndex:
    """Chỉ mục Locality-Sensitive Hashing chia 16 dải × 8 hàng để sàng lọc cặp tương đồng nhanh."""

    def __init__(self, bands: int = _MINHASH_BANDS, rows: int = _MINHASH_ROWS) -> None:
        self.bands = bands
        self.rows = rows
        self._buckets: list[dict[tuple[int, ...], set[str]]] = [
            defaultdict(set) for _ in range(bands)
        ]

    def add(self, doc_id: str, signature: tuple[int, ...]) -> None:
        if len(signature) < self.bands * self.rows:
            return
        if all(v == _MERSENNE_PRIME for v in signature):
            return
        for b in range(self.bands):
            band_key = signature[b * self.rows : (b + 1) * self.rows]
            self._buckets[b][band_key].add(doc_id)

    def query(self, signature: tuple[int, ...], exclude_id: str | None = None) -> set[str]:
        candidates: set[str] = set()
        if len(signature) < self.bands * self.rows:
            return candidates
        if all(v == _MERSENNE_PRIME for v in signature):
            return candidates
        for b in range(self.bands):
            band_key = signature[b * self.rows : (b + 1) * self.rows]
            hits = self._buckets[b].get(band_key)
            if hits:
                candidates.update(hits)
        if exclude_id is not None:
            candidates.discard(exclude_id)
        return candidates


# ---------------------------------------------------------------------------
# Tầng 4: Seed-and-Extend Exact Span Aligner (cảm hứng từ NoplagLabs/noplag-engine)
# ---------------------------------------------------------------------------


def seed_and_extend_align(
    tokens_a: list[str],
    tokens_b: list[str],
    fp_a: dict[int, list[int]],
    fp_b: dict[int, list[int]],
    k: int = 5,
    max_gap: int = 3,
    min_span_words: int = 7,
    max_spans: int = 12,
) -> list[dict[str, Any]]:
    """Gieo hạt trên các vân tay Winnowing chung và mở rộng hai chiều để truy vết đoạn trùng khớp.

    Vì sao dùng Seed-and-Extend: Thay vì chỉ đưa một con số % trừu tượng, thuật toán chỉ rõ
    từng đoạn bị sao chép (chấp nhận xen tối đa `max_gap` từ sửa nhẹ như đảo/thêm 1-2 từ)
    để người dùng và giảng viên kiểm chứng minh bạch bằng mắt.
    """
    shared_hashes = set(fp_a.keys()) & set(fp_b.keys())
    if not shared_hashes:
        return []

    raw_intervals: list[tuple[int, int, int, int]] = []
    # Giới hạn số hạt xử lý cho các hash lặp quá nhiều để giữ độ phức tạp tuyến tính
    for hval in shared_hashes:
        pos_list_a = fp_a[hval][:6]
        pos_list_b = fp_b[hval][:6]
        for pa in pos_list_a:
            for pb in pos_list_b:
                # Xác nhận khớp chính xác k-gram hạt giống trước khi mở rộng
                if tokens_a[pa : pa + k] != tokens_b[pb : pb + k]:
                    continue
                la, lb = pa, pb
                ra, rb = pa + k, pb + k
                # Mở rộng sang trái
                while la > 0 and lb > 0 and tokens_a[la - 1] == tokens_b[lb - 1]:
                    la -= 1
                    lb -= 1
                # Mở rộng sang phải (cho phép bỏ qua tối đa 1 từ chèn/đổi nhỏ nếu 2 từ kế khớp lại)
                while ra < len(tokens_a) and rb < len(tokens_b):
                    if tokens_a[ra] == tokens_b[rb]:
                        ra += 1
                        rb += 1
                    elif (
                        ra + 2 < len(tokens_a)
                        and rb + 2 < len(tokens_b)
                        and tokens_a[ra + 1 : ra + 3] == tokens_b[rb + 1 : rb + 3]
                    ):
                        ra += 3
                        rb += 3
                    else:
                        break
                raw_intervals.append((la, ra, lb, rb))

    if not raw_intervals:
        return []

    # Hợp nhất các khoảng chồng lấn hoặc cách nhau <= max_gap từ trên cùng đường chéo
    raw_intervals.sort(key=lambda it: (it[0], it[2], -(it[1] - it[0])))
    merged: list[list[int]] = []
    for la, ra, lb, rb in raw_intervals:
        if not merged:
            merged.append([la, ra, lb, rb])
            continue
        prev = merged[-1]
        if la <= prev[1] + max_gap and abs((lb - la) - (prev[2] - prev[0])) <= max_gap + 2:
            prev[1] = max(prev[1], ra)
            prev[3] = max(prev[3], rb)
        else:
            merged.append([la, ra, lb, rb])

    spans: list[dict[str, Any]] = []
    for la, ra, lb, rb in merged:
        word_len = ra - la
        if word_len < min_span_words:
            continue
        excerpt_a = " ".join(tokens_a[la : min(ra, la + 45)])
        excerpt_b = " ".join(tokens_b[lb : min(rb, lb + 45)])
        if ra - la > 45:
            excerpt_a += " ..."
        if rb - lb > 45:
            excerpt_b += " ..."
        spans.append(
            {
                "word_length": word_len,
                "doc_a_token_range": [la, ra],
                "doc_b_token_range": [lb, rb],
                "excerpt_a": excerpt_a,
                "excerpt_b": excerpt_b,
            }
        )

    spans.sort(key=lambda s: s["word_length"], reverse=True)
    return spans[:max_spans]


# ---------------------------------------------------------------------------
# Tầng 5: Multi-Resolution TF-IDF Cosine
# ---------------------------------------------------------------------------


def _compute_tfidf_cosine_pct(tokens_a: list[str], tokens_b: list[str]) -> float:
    if len(tokens_a) < 5 or len(tokens_b) < 5:
        return 0.0
    clean_a, clean_b = " ".join(tokens_a), " ".join(tokens_b)

    def _cos(vec: TfidfVectorizer) -> float:
        try:
            mat = vec.fit_transform([clean_a, clean_b])
            if mat.shape[1] == 0:
                return 0.0
            val = float(cosine_similarity(mat[0:1], mat[1:2])[0, 0])
            return max(0.0, min(1.0, val))
        except ValueError:
            return 0.0

    alpha_pat = r"(?u)\b[^\W\d_][\w]{1,}\b"
    sim_word = _cos(
        TfidfVectorizer(ngram_range=(1, 2), sublinear_tf=True, stop_words=BILINGUAL_STOPWORDS, token_pattern=alpha_pat)
    )
    sim_phrase = _cos(
        TfidfVectorizer(ngram_range=(2, 3), sublinear_tf=True, stop_words=BILINGUAL_STOPWORDS, token_pattern=alpha_pat)
    )
    sim_char = _cos(TfidfVectorizer(analyzer="char_wb", ngram_range=(4, 5), sublinear_tf=True))
    return round(100.0 * (0.25 * sim_word + 0.50 * sim_phrase + 0.25 * sim_char), 2)


# ---------------------------------------------------------------------------
# Tầng 6: Structural Cadence Alignment (Needleman-Wunsch)
# ---------------------------------------------------------------------------


def _compress_block_runs(seq: list[str], max_run: int = 2) -> list[str]:
    out: list[str] = []
    prev = None
    run = 0
    for tok in seq:
        if tok == prev:
            run += 1
            if run <= max_run:
                out.append(tok)
        else:
            prev = tok
            run = 1
            out.append(tok)
    return out


def needleman_wunsch_similarity(
    seq_a: list[str],
    seq_b: list[str],
    soft_pairs: set[frozenset[str]] | None = None,
) -> float:
    """Gióng hàng toàn cục Needleman-Wunsch với bộ nhớ O(N) và chuẩn hóa [0..100]."""
    m, n = len(seq_a), len(seq_b)
    if m == 0 or n == 0:
        return 0.0
    compat = soft_pairs if soft_pairs is not None else NW_SOFT_COMPATIBLE_PAIRS
    prev = [j * NW_GAP_PENALTY for j in range(n + 1)]
    curr = [0.0] * (n + 1)

    for i in range(1, m + 1):
        curr[0] = i * NW_GAP_PENALTY
        tok_a = seq_a[i - 1]
        for j in range(1, n + 1):
            tok_b = seq_b[j - 1]
            if tok_a == tok_b:
                sub = NW_MATCH_SCORE
            elif frozenset({tok_a, tok_b}) in compat:
                sub = NW_SOFT_MATCH_SCORE
            else:
                sub = NW_MISMATCH_SCORE
            curr[j] = max(prev[j - 1] + sub, prev[j] + NW_GAP_PENALTY, curr[j - 1] + NW_GAP_PENALTY)
        prev, curr = curr, prev

    max_possible = NW_MATCH_SCORE * max(m, n)
    return round(max(0.0, min(100.0, (prev[n] / max_possible) * 100.0)), 2) if max_possible > 0 else 0.0


# ---------------------------------------------------------------------------
# Tầng 7: Cross-Lingual Academic Concept & Citation Anchor Isomorphism
# ---------------------------------------------------------------------------


def extract_concept_sequence(text: str) -> list[str]:
    """Ánh xạ văn bản tiếng Việt hoặc tiếng Anh sang chuỗi mã khái niệm bất biến ngôn ngữ."""
    norm = normalize_math_unicode(text or "")
    hits: list[tuple[int, str]] = []
    for cid, pats in _COMPILED_CONCEPTS:
        for pat in pats:
            for m in pat.finditer(norm):
                hits.append((m.start(), cid))
                break
    hits.sort(key=lambda x: x[0])
    # Khử trùng lặp liên tiếp giữ nguyên thứ tự triển khai lập luận
    seq: list[str] = []
    for _, cid in hits:
        if not seq or seq[-1] != cid:
            seq.append(cid)
    return seq


def extract_citation_anchors(text: str) -> set[str]:
    """Trích xuất mỏ neo trích dẫn (tác giả + năm) để phát hiện sao chép chuỗi trích dẫn xuyên ngôn ngữ."""
    norm = normalize_math_unicode(text or "")
    anchors: set[str] = set()
    for m in _CITATION_ANCHOR_RE.finditer(norm):
        surname = normalize_for_shingling(m.group(1))
        year = m.group(2)
        if len(surname) >= 3 and surname not in {"nam", "năm", "thang", "tháng", "chuong", "chương", "section", "table", "figure"}:
            anchors.add(f"{surname}:{year}")
    return anchors


# ---------------------------------------------------------------------------
# Hàm so sánh cặp tài liệu & quét cả thư mục (Corpus Scan)
# ---------------------------------------------------------------------------


def compare_documents(
    doc_a: dict[str, Any],
    doc_b: dict[str, Any],
    whitelist: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Đối chiếu đạo văn 7 tầng giữa hai tài liệu đã phân tích bởi `ingest.parse_document`."""
    wl_5grams: set[str] = set(whitelist.get("word_5grams") or set()) if whitelist else set()
    wl_25chars: set[str] = set(whitelist.get("char_25grams") or set()) if whitelist else set()

    text_a = doc_a.get("raw_text") or ""
    text_b = doc_b.get("raw_text") or ""
    toks_a = tokenize_words_unicode(text_a)
    toks_b = tokenize_words_unicode(text_b)

    # Tầng 1: Raw vs. Net Shingles (word 5-gram & char 25-gram)
    raw_w5_a, raw_w5_b = _extract_word_shingles(toks_a, 5), _extract_word_shingles(toks_b, 5)
    raw_union = len(raw_w5_a | raw_w5_b)
    raw_inter = len(raw_w5_a & raw_w5_b)
    raw_jaccard_pct = round(100.0 * raw_inter / raw_union, 2) if raw_union else 0.0

    net_w5_a = raw_w5_a - wl_5grams
    net_w5_b = raw_w5_b - wl_5grams
    net_union = len(net_w5_a | net_w5_b)
    net_inter = len(net_w5_a & net_w5_b)
    net_jaccard_pct = round(100.0 * net_inter / net_union, 2) if net_union else 0.0
    net_containment_pct = (
        round(100.0 * net_inter / min(len(net_w5_a), len(net_w5_b)), 2)
        if net_w5_a and net_w5_b
        else 0.0
    )

    norm_a, norm_b = normalize_for_shingling(text_a), normalize_for_shingling(text_b)
    net_c25_a = _extract_char_shingles(norm_a, 25) - wl_25chars
    net_c25_b = _extract_char_shingles(norm_b, 25) - wl_25chars
    c25_union = len(net_c25_a | net_c25_b)
    net_char25_pct = round(100.0 * len(net_c25_a & net_c25_b) / c25_union, 2) if c25_union else 0.0

    # Tầng 2: MOSS Winnowing
    fp_a = winnow_fingerprints(toks_a, k=5, w=4, whitelist_shingles=wl_5grams)
    fp_b = winnow_fingerprints(toks_b, k=5, w=4, whitelist_shingles=wl_5grams)
    winnow_pct = _winnowing_similarity(fp_a, fp_b)

    # Tầng 3: MinHash Estimate trên Net 5-grams
    sig_a = compute_minhash_signature(net_w5_a)
    sig_b = compute_minhash_signature(net_w5_b)
    minhash_pct = minhash_jaccard_estimate(sig_a, sig_b)

    # Tầng 4: Seed-and-Extend Exact Span Aligner
    aligned_spans = seed_and_extend_align(toks_a, toks_b, fp_a, fp_b)

    # Tầng 5: TF-IDF Cosine sau khi tách whitelist
    clean_toks_a = _strip_whitelisted_tokens(toks_a, wl_5grams)
    clean_toks_b = _strip_whitelisted_tokens(toks_b, wl_5grams)
    tfidf_pct = _compute_tfidf_cosine_pct(clean_toks_a, clean_toks_b)

    # Tầng 6: Needleman-Wunsch Structural Cadence
    seq_blk_a = _compress_block_runs([str(x).upper() for x in (doc_a.get("block_sequence") or [])][:160])
    seq_blk_b = _compress_block_runs([str(x).upper() for x in (doc_b.get("block_sequence") or [])][:160])
    structural_pct = needleman_wunsch_similarity(seq_blk_a, seq_blk_b)

    # Tầng 7: Đồng cấu khái niệm song ngữ & Mỏ neo trích dẫn
    concepts_a = extract_concept_sequence(text_a)
    concepts_b = extract_concept_sequence(text_b)
    cset_a, cset_b = set(concepts_a), set(concepts_b)
    shared_concepts = sorted(cset_a & cset_b)
    concept_jaccard = (
        100.0 * len(shared_concepts) / len(cset_a | cset_b) if (cset_a | cset_b) else 0.0
    )
    concept_order = needleman_wunsch_similarity(concepts_a[:80], concepts_b[:80], soft_pairs=set())
    concept_score_pct = round(0.55 * concept_jaccard + 0.45 * concept_order, 2)

    cites_a = extract_citation_anchors(text_a)
    cites_b = extract_citation_anchors(text_b)
    shared_cites = sorted(cites_a & cites_b)
    cite_union = len(cites_a | cites_b)
    citation_anchor_pct = round(100.0 * len(shared_cites) / cite_union, 2) if cite_union else 0.0

    # Phân biệt cặp cùng ngôn ngữ vs xuyên ngôn ngữ (EN <-> VI)
    lang_a = str(doc_a.get("language") or "vi")
    lang_b = str(doc_b.get("language") or "vi")
    is_cross_lingual = {lang_a, lang_b} == {"en", "vi"}

    if is_cross_lingual:
        overall = (
            CROSS_LINGUAL_WEIGHTS["concept_and_anchor_pct"] * concept_score_pct
            + CROSS_LINGUAL_WEIGHTS["structural_cadence_pct"] * structural_pct
            + CROSS_LINGUAL_WEIGHTS["citation_anchor_pct"] * citation_anchor_pct
        )
    else:
        effective_net_ngram = max(net_jaccard_pct, 0.70 * net_containment_pct, 0.85 * net_char25_pct)
        overall = (
            SAME_LANG_WEIGHTS["net_jaccard_5gram_pct"] * effective_net_ngram
            + SAME_LANG_WEIGHTS["winnowing_fingerprint_pct"] * winnow_pct
            + SAME_LANG_WEIGHTS["tfidf_cosine_pct"] * tfidf_pct
            + SAME_LANG_WEIGHTS["structural_cadence_pct"] * structural_pct
            + SAME_LANG_WEIGHTS["concept_and_anchor_pct"] * concept_score_pct
        )
        # Bảo vệ chống false negative khi một đoạn dài bị chép nguyên văn vào bài dài hơn
        if aligned_spans and aligned_spans[0]["word_length"] >= 25:
            overall = max(overall, min(92.0, 35.0 + aligned_spans[0]["word_length"] * 0.8))

    overall_score = round(max(0.0, min(100.0, overall)), 2)
    risk = classify_risk(overall_score)
    wl_dropped_count = max(0, raw_inter - net_inter)

    return {
        "doc_a": doc_a.get("file_name", "doc_a"),
        "doc_b": doc_b.get("file_name", "doc_b"),
        "languages": [lang_a, lang_b],
        "is_cross_lingual": is_cross_lingual,
        "overall_similarity_pct": overall_score,
        "risk_level": risk,
        "layers": {
            "raw_jaccard_5gram_pct": raw_jaccard_pct,
            "net_jaccard_5gram_pct": net_jaccard_pct,
            "net_containment_5gram_pct": net_containment_pct,
            "net_char25_jaccard_pct": net_char25_pct,
            "whitelist_excluded_shared_5grams": wl_dropped_count,
            "winnowing_fingerprint_pct": winnow_pct,
            "minhash_jaccard_estimate_pct": minhash_pct,
            "tfidf_cosine_pct": tfidf_pct,
            "structural_cadence_pct": structural_pct,
            "cross_lingual_concept_pct": concept_score_pct,
            "citation_anchor_overlap_pct": citation_anchor_pct,
        },
        "shared_concepts_sample": shared_concepts[:15],
        "shared_citations": shared_cites[:15],
        "aligned_spans": aligned_spans,
    }


def scan_corpus(
    docs: list[dict[str, Any]],
    whitelist: dict[str, Any] | None = None,
    lsh_fallback_max_docs: int = 12,
) -> dict[str, Any]:
    """Quét trùng lặp trên cả tập nhiều tài liệu bằng sàng lọc MinHash + LSH rồi đối chiếu 7 tầng."""
    wl_5grams: set[str] = set(whitelist.get("word_5grams") or set()) if whitelist else set()
    lsh = LSHIndex()
    doc_map: dict[str, dict[str, Any]] = {}
    sigs: dict[str, tuple[int, ...]] = {}

    for idx, doc in enumerate(docs):
        doc_id = f"{idx:03d}_{doc.get('file_name', 'doc')}"
        doc_map[doc_id] = doc
        toks = tokenize_words_unicode(doc.get("raw_text") or "")
        net_w5 = _extract_word_shingles(toks, 5) - wl_5grams
        sig = compute_minhash_signature(net_w5)
        sigs[doc_id] = sig
        lsh.add(doc_id, sig)

    doc_ids = list(doc_map.keys())
    candidate_pairs: set[tuple[str, str]] = set()
    if len(doc_ids) <= lsh_fallback_max_docs:
        # Tập nhỏ (<= 12 bài): so sánh đủ mọi cặp để bắt cả đạo văn dịch thuật xuyên ngôn ngữ
        for i in range(len(doc_ids)):
            for j in range(i + 1, len(doc_ids)):
                candidate_pairs.add((doc_ids[i], doc_ids[j]))
    else:
        for did in doc_ids:
            for cand in lsh.query(sigs[did], exclude_id=did):
                pair = tuple(sorted((did, cand)))
                candidate_pairs.add((pair[0], pair[1]))

    comparisons = [
        compare_documents(doc_map[a], doc_map[b], whitelist=whitelist)
        for a, b in sorted(candidate_pairs)
    ]
    comparisons.sort(key=lambda c: c["overall_similarity_pct"], reverse=True)

    return {
        "document_count": len(docs),
        "pairs_evaluated": len(comparisons),
        "screening_mode": "exhaustive_all_pairs" if len(doc_ids) <= lsh_fallback_max_docs else "minhash_lsh_screened",
        "max_similarity_pct": comparisons[0]["overall_similarity_pct"] if comparisons else 0.0,
        "comparisons": comparisons,
    }
