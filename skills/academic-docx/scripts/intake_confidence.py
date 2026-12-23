"""
Module đánh giá độ tin cậy đầu vào (Confidence Scoring) và điều khiển chọn lọc
thông tin (Selective Information Gating) cho quy trình soạn thảo học thuật.

Thành phần chính:
- Cấu trúc dữ liệu: ExtractedField, EvidenceChunk, IntakeReport.
- Gộp điểm tin cậy Bayesian log-odds: combine_evidence_scores.
- Bộ cổng chọn lọc 3 tầng: InformationGate (AUTO_ACCEPT / NEEDS_CONFIRMATION / REJECT_OR_HOLD).
- Lọc bằng chứng tinh gọn theo ngân sách từ bằng MMR: select_salient_evidence.
- Phân tích đầu vào đa định dạng (.pdf, .docx, .txt, .md): analyze_intake và CLI.
"""
from __future__ import annotations

import argparse
import dataclasses
from dataclasses import dataclass, field
import json
import math
import pathlib
import re
import sys
import tomllib
from typing import Any

import docx
import fitz
import numpy as np
import pdfplumber
from sklearn.feature_extraction.text import TfidfVectorizer


# ---------------------------------------------------------------------------
# Hằng số cấu hình & trọng số độ tin cậy nguồn (không hardcode rải rác)
# ---------------------------------------------------------------------------

TIER_AUTO_ACCEPT = "AUTO_ACCEPT"
TIER_NEEDS_CONFIRMATION = "NEEDS_CONFIRMATION"
TIER_REJECT_OR_HOLD = "REJECT_OR_HOLD"

DEFAULT_AUTO_THRESHOLD = 0.85
DEFAULT_CONFIRM_THRESHOLD = 0.55
DIAGRAM_TEXT_CONFIDENCE_CAP = 0.42  # Luôn nhỏ hơn ngưỡng 0.45 để buộc soi ảnh PNG
DECORATIVE_IMAGE_AREA_RATIO = 0.025  # Ảnh nhỏ hơn 2.5% diện tích trang thường là logo/biểu trưng
HEADER_FOOTER_BAND_RATIO = 0.12  # Dải đầu/chân trang (12% trên và dưới) chứa kẻ ngang/logo lặp

# Độ tin cậy cơ sở theo loại nguồn trích xuất:
# XML cấu trúc rõ đáng tin nhất; nhãn gần hình vẽ hoặc text nhiễu có độ tin cậy thấp.
SOURCE_RELIABILITY: dict[str, float] = {
    "docx_xml_table": 0.98,
    "docx_xml": 0.96,
    "pdf_table": 0.90,
    "pdf_digital": 0.90,
    "plain_text": 0.88,
    "noisy_text": 0.55,
    "diagram_label": 0.25,
}

# Danh sách chuẩn 13 thể loại tài liệu học thuật của hệ thống
CANONICAL_GENRES: tuple[str, ...] = (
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
)

# Bộ từ khóa nội bộ đầy đủ (fallback khi chưa có mandatory_rules.toml và bổ trợ khi đã có)
# Tách strong_keywords (đặc trưng cao) và keywords (hỗ trợ) để tăng độ chính xác phân loại.
DEFAULT_GENRE_SPECS: dict[str, dict[str, Any]] = {
    "thesis_capstone": {
        "display_name": "Khóa luận / Luận văn tốt nghiệp",
        "recommended_profile": "A",
        "strong_keywords": [
            "khóa luận tốt nghiệp",
            "luận văn tốt nghiệp",
            "luận văn thạc sĩ",
            "đồ án tốt nghiệp",
            "graduation thesis",
            "bachelor thesis",
            "master thesis",
            "capstone project",
            "hội đồng bảo vệ",
            "bố cục khóa luận",
            "bố cục luận văn",
        ],
        "keywords": [
            "lời cam đoan",
            "lời cảm ơn",
            "tính cấp thiết của đề tài",
            "đối tượng và phạm vi nghiên cứu",
            "mục lục",
            "danh mục hình",
            "danh mục bảng",
            "giảng viên hướng dẫn",
            "khóa luận",
            "luận văn",
            "capstone",
        ],
    },
    "essay_political_social": {
        "display_name": "Tiểu luận lý luận chính trị & xã hội",
        "recommended_profile": "A",
        "strong_keywords": [
            "tiểu luận",
            "triết học mác",
            "mác - lênin",
            "mác-lênin",
            "kinh tế chính trị",
            "chủ nghĩa xã hội khoa học",
            "tư tưởng hồ chí minh",
            "lịch sử đảng",
            "pháp luật đại cương",
            "lý luận chính trị",
            "duy vật biện chứng",
            "duy vật lịch sử",
            "giá trị thặng dư",
            "kinh tế thị trường định hướng",
            "political essay",
            "social essay",
        ],
        "keywords": [
            "liên hệ thực tiễn",
            "liên hệ bản thân",
            "vận dụng quan điểm",
            "ý nghĩa phương pháp luận",
            "quy luật lượng chất",
            "quy luật mâu thuẫn",
            "nhà nước pháp quyền",
            "giai cấp công nhân",
            "bản chất xã hội",
            "tư tưởng đạo đức",
            "bài tiểu luận",
        ],
    },
    "case_study_econ_biz": {
        "display_name": "Báo cáo Case Study Kinh tế / Quản trị / Luật",
        "recommended_profile": "A",
        "strong_keywords": [
            "case study",
            "phân tích tình huống",
            "tình huống quản trị",
            "tình huống kinh doanh",
            "tình huống pháp lý",
            "business case",
            "swot",
            "pestel",
            "năm lực lượng cạnh tranh",
            "porter",
            "ma trận bcg",
            "quản trị chiến lược",
            "marketing mix",
        ],
        "keywords": [
            "chiến lược kinh doanh",
            "phân tích doanh nghiệp",
            "báo cáo tài chính",
            "chuỗi cung ứng",
            "định giá doanh nghiệp",
            "lợi thế cạnh tranh",
            "quản trị rủi ro",
            "thị phần",
            "khách hàng mục tiêu",
            "kiến nghị quản trị",
            "strategic analysis",
            "financial ratio",
        ],
    },
    "research_imrad": {
        "display_name": "Báo cáo nghiên cứu khoa học (IMRaD)",
        "recommended_profile": "A",
        "strong_keywords": [
            "imrad",
            "nghiên cứu khoa học",
            "đề tài nckh",
            "nckh sinh viên",
            "bài báo khoa học",
            "research paper",
            "scientific paper",
            "results and discussion",
            "kết quả và thảo luận",
            "experimental setup",
            "ablation study",
            "thiết kế thực nghiệm",
        ],
        "keywords": [
            "abstract",
            "tóm tắt nghiên cứu",
            "methodology",
            "phương pháp nghiên cứu",
            "giả thuyết nghiên cứu",
            "research hypothesis",
            "câu hỏi nghiên cứu",
            "research question",
            "baseline",
            "đánh giá định lượng",
            "tổng quan nghiên cứu",
            "độ chính xác",
            "f1-score",
            "benchmark",
        ],
    },
    "literature_review": {
        "display_name": "Tổng quan tài liệu hệ thống (PRISMA / Literature Review)",
        "recommended_profile": "A",
        "strong_keywords": [
            "literature review",
            "systematic review",
            "tổng quan tài liệu",
            "prisma",
            "meta-analysis",
            "phân tích gộp",
            "scoping review",
            "inclusion criteria",
            "exclusion criteria",
            "tiêu chí lựa chọn",
            "tiêu chí loại trừ",
            "search string",
        ],
        "keywords": [
            "sàng lọc tài liệu",
            "khoảng trống nghiên cứu",
            "research gap",
            "scopus",
            "web of science",
            "pubmed",
            "google scholar",
            "bibliometric",
            "tổng hợp nghiên cứu",
            "sơ đồ luồng sàng lọc",
            "từ khóa tìm kiếm",
            "nghiên cứu tiền nhiệm",
        ],
    },
    "data_regression_report": {
        "display_name": "Báo cáo phân tích dữ liệu, thống kê & hồi quy",
        "recommended_profile": "A",
        "strong_keywords": [
            "hồi quy tuyến tính",
            "hồi quy đa biến",
            "phân tích hồi quy",
            "linear regression",
            "multiple regression",
            "ordinary least squares",
            "ols",
            "r-squared",
            "adjusted r",
            "rmse",
            "đa cộng tuyến",
            "vif",
            "phương sai thay đổi",
            "heteroscedasticity",
            "durbin-watson",
            "regression report",
            "data analysis report",
        ],
        "keywords": [
            "bình phương tối thiểu",
            "anova",
            "p-value",
            "phần dư",
            "residuals",
            "tự tương quan",
            "khoảng tin cậy",
            "confidence interval",
            "prediction interval",
            "biến phụ thuộc",
            "biến độc lập",
            "hệ số tương quan",
            "kiểm định giả thuyết",
            "phân tích dữ liệu",
            "thống kê mô tả",
            "mae",
            "hồi quy",
        ],
    },
    "software_project": {
        "display_name": "Báo cáo đồ án phần mềm / Web / CSDL",
        "recommended_profile": "A",
        "strong_keywords": [
            "đồ án phần mềm",
            "đồ án môn học",
            "đồ án chuyên ngành",
            "đồ án ứng dụng",
            "software project",
            "software engineering",
            "đặc tả yêu cầu",
            "srs",
            "use case",
            "class diagram",
            "sequence diagram",
            "biểu đồ lớp",
            "biểu đồ tuần tự",
            "erd",
            "entity relationship",
        ],
        "keywords": [
            "kiến trúc hệ thống",
            "system architecture",
            "rest api",
            "frontend",
            "backend",
            "microservice",
            "test case",
            "kiểm thử phần mềm",
            "cơ sở dữ liệu",
            "uml",
            "triển khai hệ thống",
            "ứng dụng web",
            "ứng dụng di động",
            "chức năng hệ thống",
            "phân tích thiết kế",
        ],
    },
    "lab_report": {
        "display_name": "Báo cáo thực hành / Phiếu nộp bài Lab",
        "recommended_profile": "B",
        "strong_keywords": [
            "báo cáo thực hành",
            "phiếu nộp bài lab",
            "phiếu nộp bài thực hành",
            "phiếu nộp bài",
            "bài thực hành",
            "bài tập thực hành",
            "lab report",
            "laboratory report",
            "bài lab",
            "mục tiêu thực hành",
            "môi trường thực hành",
            "kết quả thực hành",
            "#include",
            "int main",
        ],
        "keywords": [
            "printf",
            "scanf",
            "struct",
            "void",
            "test case",
            "tuần",
            "lab",
            "bài làm",
            "lab 1",
            "lab 2",
            "lab 3",
            "lab 4",
            "lab 5",
            "lab 6",
            "lab 7",
            "lab 8",
            "lab 9",
            "lab 10",
            "chụp màn hình kết quả",
            "kết quả chạy chương trình",
            "mã nguồn",
            "thực hành",
            "buổi thực hành",
            "nhận xét sau khi thực hành",
        ],
    },
    "math_stem_solutions": {
        "display_name": "Bài giải Toán học / STEM",
        "recommended_profile": "A",
        "strong_keywords": [
            "đại số tuyến tính",
            "linear algebra",
            "gram-schmidt",
            "khử gauss",
            "gaussian elimination",
            "ma trận chuyển cơ sở",
            "chéo hóa ma trận",
            "trị riêng",
            "vector riêng",
            "eigenvalue",
            "eigenvector",
            "kirchhoff",
            "mạch điện",
            "phương trình vi phân",
            "differential equation",
            "bài giải toán",
        ],
        "keywords": [
            "giải tích",
            "calculus",
            "không gian vector",
            "độc lập tuyến tính",
            "định thức",
            "tích phân",
            "đạo hàm",
            "ma trận",
            "hệ phương trình tuyến tính",
            "chứng minh định lý",
            "mạng lưới giao thông",
            "tối ưu hóa",
            "xác suất",
        ],
    },
    "network_exam": {
        "display_name": "Bài thi & Lab Mạng máy tính",
        "recommended_profile": "B",
        "strong_keywords": [
            "mạng máy tính",
            "computer network",
            "flsm",
            "vlsm",
            "subnetting",
            "chia mạng con",
            "subnet mask",
            "wildcard mask",
            "ripv2",
            "eigrp",
            "ospf",
            "packet tracer",
            "cisco ios",
            "bảng địa chỉ ip",
        ],
        "keywords": [
            "vlan",
            "trunking",
            "acl",
            "access control list",
            "nat",
            "dhcp",
            "router",
            "switch",
            "định tuyến tĩnh",
            "định tuyến động",
            "default gateway",
            "cidr",
            "subnet",
            "ip addressing",
            "cấu hình router",
            "topology",
        ],
    },
    "internship_report": {
        "display_name": "Báo cáo thực tập doanh nghiệp",
        "recommended_profile": "A",
        "strong_keywords": [
            "báo cáo thực tập",
            "thực tập tốt nghiệp",
            "thực tập doanh nghiệp",
            "internship report",
            "nhật ký thực tập",
            "internship diary",
            "đơn vị thực tập",
            "doanh nghiệp thực tập",
            "cán bộ hướng dẫn tại doanh nghiệp",
        ],
        "keywords": [
            "giới thiệu công ty",
            "cơ cấu tổ chức doanh nghiệp",
            "công việc được giao",
            "nhận xét của đơn vị thực tập",
            "kiến tập",
            "thực tập chuyên ngành",
            "tuần thực tập",
            "bảo mật nda",
            "quy trình làm việc tại công ty",
        ],
    },
    "presentation_handout": {
        "display_name": "Tài liệu phát tay đi kèm thuyết trình (Handout)",
        "recommended_profile": "B",
        "strong_keywords": [
            "presentation handout",
            "tài liệu phát tay",
            "đi kèm slide",
            "handout",
            "tóm tắt thuyết trình",
            "seminar handout",
            "tài liệu tóm tắt buổi báo cáo",
        ],
        "keywords": [
            "slide thuyết trình",
            "slide deck",
            "nhóm thuyết trình",
            "key takeaways",
            "tóm lược 1-2 trang",
            "tóm tắt cho người nghe",
            "buổi thuyết trình",
            "phát tay",
        ],
    },
    "exam_answer_sheet": {
        "display_name": "Phiếu trả lời bài thi tự luận / kiểm tra",
        "recommended_profile": "B",
        "strong_keywords": [
            "phiếu trả lời",
            "phiếu nộp bài thi",
            "bài thi tự luận",
            "đề thi tự luận",
            "exam answer sheet",
            "answer sheet",
            "written exam",
            "bài làm sinh viên",
            "thời gian làm bài",
        ],
        "keywords": [
            "bài làm",
            "phiếu nộp bài",
            "kiểm tra giữa kỳ",
            "kiểm tra cuối kỳ",
            "thi giữa kỳ",
            "thi cuối kỳ",
            "đề kiểm tra",
            "không được sử dụng tài liệu",
            "trả lời ngắn",
            "câu hỏi tự luận",
            "phòng thi",
            "mã đề",
            "test case",
        ],
    },
}

_VI_DIACRITICS_RE = re.compile(
    r"[ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]",
    re.IGNORECASE,
)
_VI_STOPWORDS = frozenset(
    {
        "của", "và", "là", "các", "trong", "được", "với", "cho", "này", "một",
        "không", "những", "khi", "theo", "từ", "về", "trên", "tại", "bài",
        "câu", "chương", "điểm", "tài", "liệu", "báo", "cáo", "yêu", "cầu",
        "trình", "bày", "phân", "tích", "kết", "quả", "thực", "hiện",
    }
)
_EN_STOPWORDS = frozenset(
    {
        "the", "and", "of", "to", "in", "is", "for", "with", "that", "this",
        "are", "from", "by", "on", "as", "an", "be", "at", "which", "or",
        "report", "section", "table", "figure", "question", "analysis",
        "results", "method", "conclusion", "submit", "must", "should",
    }
)

_NUMBER_CLAIM_RE = re.compile(
    r"(?<!\w)(?:\d+(?:[.,]\d+)?\s*(?:%|phần trăm|điểm|pts|points|trang|pages?|từ|words?|cm|mm|inch|pt|mb|gb|ms|hz|v|a|ohm|km|kg|tỷ|triệu|nghìn|năm))"
    r"|(?:\b(?:r\^2|r²|adj\.?\s*r|rmse|mae|vif|p\s*[<=>]\s*0?[.,]\d+|f\(\d+|t\(\d+)\b)"
    r"|(?:\b\d{1,3}(?:[.,]\d{3})+\b)",
    re.IGNORECASE,
)
_ANY_NUMBER_RE = re.compile(r"\b\d+(?:[.,]\d+)?\b")
_CITATION_CLAIM_RE = re.compile(
    r"(?:\([A-ZÀ-Ỵ][^()]{1,60},\s*(?:19|20)\d{2}[a-z]?\))"
    r"|(?:\[\d+(?:\s*[-–,]\s*\d+)*\])"
    r"|(?:\b(?:doi|isbn)\s*[:=]?\s*[\w./-]+)"
    r"|(?:\b(?:theo|according\s+to)\s+[A-ZÀ-Ỵ][\w\s.&-]{2,50}\s*\((?:19|20)\d{2}\))"
    r"|(?:\b(?:nghị\s+định|luật|thông\s+tư|quyết\s+định)\s+(?:số\s+)?\d+/\d{4})",
    re.IGNORECASE,
)
_UNVERIFIED_MARKER_RE = re.compile(
    r"(?:\[\s*(?:citation\s+needed|cần\s+nguồn|chưa\s+kiểm\s+chứng|unverified|todo|tbd)\s*\])"
    r"|(?:\b(?:chưa\s+kiểm\s+chứng|chưa\s+xác\s+minh|chưa\s+rõ\s+nguồn|ước\s+tính\s+chưa\s+rõ|unverified|unconfirmed)\b)",
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Cấu trúc dữ liệu cốt lõi (@dataclass)
# ---------------------------------------------------------------------------


@dataclass
class ExtractedField:
    """Một trường thông tin trích xuất kèm độ tin cậy, phân tầng cổng và bằng chứng."""

    name: str
    value: Any
    confidence: float
    tier: str
    provenance: list[dict[str, Any]] = field(default_factory=list)
    reasons: list[str] = field(default_factory=list)
    top_candidates: list[dict[str, Any]] | None = None

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "name": self.name,
            "value": self.value,
            "confidence": round(float(self.confidence), 4),
            "tier": self.tier,
            "provenance": self.provenance,
            "reasons": self.reasons,
        }
        if self.top_candidates is not None:
            payload["top_candidates"] = self.top_candidates
        return payload


@dataclass
class EvidenceChunk:
    """Một đoạn trích xuất từ tài liệu đầu vào dùng cho lọc MMR theo ngân sách từ."""

    chunk_id: str
    text: str
    source: str
    page: int | None
    has_numbers: bool
    has_citation: bool
    extraction_reliability: float
    confidence: float = 0.0
    relevance_score: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return {
            "chunk_id": self.chunk_id,
            "text": self.text,
            "source": self.source,
            "page": self.page,
            "has_numbers": bool(self.has_numbers),
            "has_citation": bool(self.has_citation),
            "extraction_reliability": round(float(self.extraction_reliability), 4),
            "confidence": round(float(self.confidence), 4),
            "relevance_score": round(float(self.relevance_score), 4),
        }


@dataclass
class IntakeReport:
    """Báo cáo phân tích đầu vào tổng hợp, sẵn sàng tuần tự hóa sang JSON."""

    inputs: list[dict[str, Any]]
    detected_language: ExtractedField
    detected_genre: ExtractedField
    formatting_specs: dict[str, ExtractedField]
    rubric_audit: dict[str, Any]
    diagram_pages_requiring_vision: list[dict[str, Any]]
    gated_claims: dict[str, Any]
    selected_evidence: list[EvidenceChunk]
    confirmation_questions: list[dict[str, Any]]

    def to_dict(self) -> dict[str, Any]:
        return {
            "inputs": self.inputs,
            "detected_language": self.detected_language.to_dict(),
            "detected_genre": self.detected_genre.to_dict(),
            "formatting_specs": {
                key: field_obj.to_dict()
                for key, field_obj in self.formatting_specs.items()
            },
            "rubric_audit": self.rubric_audit,
            "diagram_pages_requiring_vision": self.diagram_pages_requiring_vision,
            "gated_claims": self.gated_claims,
            "selected_evidence": [chunk.to_dict() for chunk in self.selected_evidence],
            "confirmation_questions": self.confirmation_questions,
        }


@dataclass
class _ParsedDocument:
    """Cấu trúc nội bộ gom nội dung và siêu dữ liệu kỹ thuật sau khi đọc một tệp."""

    source: str
    role: str  # "input" hoặc "rubric"
    extension: str
    text: str
    reliability: float
    page_count: int | None
    chunks: list[EvidenceChunk]
    tables: list[dict[str, Any]]
    xml_specs: dict[str, dict[str, Any]]
    diagram_pages: list[dict[str, Any]]


# ---------------------------------------------------------------------------
# 1. Thuật toán Bayesian Log-odds Pooling
# ---------------------------------------------------------------------------


def combine_evidence_scores(signals: list[tuple[float, float]]) -> float:
    """Gộp nhiều tín hiệu tin cậy độc lập theo tổng log-odds có trọng số.

    Vì sao chọn mô hình log-odds Bayesian:
    - Với giả định tiên nghiệm trung tính P0 = 0.5 (logit = 0), mỗi tín hiệu
      (p_k, w_k) đóng góp lượng bằng chứng w_k * ln(p_k / (1 - p_k)).
    - Tín hiệu p_k > 0.5 làm tăng xác suất hậu nghiệm tiệm cận 1 (không tràn biên);
      tín hiệu p_k < 0.5 (mâu thuẫn, lệch tổng điểm, văn bản nhiễu) trừ trực tiếp
      log-odds theo cường độ w_k.
    - Cắt biên p_k vào [1e-6, 1 - 1e-6] và cắt tổng log-odds vào [-35, 35]
      để loại trừ hoàn toàn lỗi chia 0, log(0) hoặc tràn số math.exp.
    """
    if not signals:
        return 0.5

    eps = 1e-6
    total_log_odds = 0.0
    for prob, weight in signals:
        w = float(weight)
        if w == 0.0:
            continue
        p_clamped = min(max(float(prob), eps), 1.0 - eps)
        logit = math.log(p_clamped / (1.0 - p_clamped))
        total_log_odds += w * logit

    # Chặn biên log-odds tránh OverflowError trong math.exp
    clamped_log_odds = min(max(total_log_odds, -35.0), 35.0)
    return 1.0 / (1.0 + math.exp(-clamped_log_odds))


# ---------------------------------------------------------------------------
# 2. Cổng chọn lọc thông tin 3 tầng (InformationGate)
# ---------------------------------------------------------------------------


class InformationGate:
    """Điều khiển phân tầng thông tin theo hai ngưỡng tin cậy và quy tắc kiểm chứng nguồn."""

    AUTO_ACCEPT = TIER_AUTO_ACCEPT
    NEEDS_CONFIRMATION = TIER_NEEDS_CONFIRMATION
    REJECT_OR_HOLD = TIER_REJECT_OR_HOLD

    def __init__(
        self,
        auto_threshold: float = DEFAULT_AUTO_THRESHOLD,
        confirm_threshold: float = DEFAULT_CONFIRM_THRESHOLD,
    ) -> None:
        if not (0.0 <= confirm_threshold <= auto_threshold <= 1.0):
            raise ValueError(
                f"Ngưỡng không hợp lệ: confirm_threshold={confirm_threshold}, "
                f"auto_threshold={auto_threshold} (cần 0 <= confirm <= auto <= 1)."
            )
        self.auto_threshold = float(auto_threshold)
        self.confirm_threshold = float(confirm_threshold)

    def classify(self, confidence: float, unverified_external: bool = False) -> str:
        """Phân loại độ tin cậy vào 3 tầng; luôn chặn AUTO_ACCEPT nếu chưa xác minh nguồn ngoài."""
        score = float(confidence)
        if score < self.confirm_threshold:
            return TIER_REJECT_OR_HOLD
        if unverified_external:
            # Nguyên tắc an toàn cứng: dữ liệu ngoài chưa xác minh không bao giờ được tự động chấp nhận
            return TIER_NEEDS_CONFIRMATION
        if score >= self.auto_threshold:
            return TIER_AUTO_ACCEPT
        return TIER_NEEDS_CONFIRMATION

    def filter_claims(self, claims: list[dict[str, Any]]) -> dict[str, Any]:
        """Tách danh sách mệnh đề thành accepted / needs_confirmation / rejected.

        Quy tắc cứng: bất kỳ mệnh đề nào chứa số liệu hoặc trích dẫn nhưng chưa
        được xác minh nguồn (verified_source=False, unverified_external=True hoặc
        thiếu bằng chứng nguồn tin cậy) sẽ bị chặn không cho vào `accepted`.
        """
        accepted: list[dict[str, Any]] = []
        needs_confirmation: list[dict[str, Any]] = []
        rejected: list[dict[str, Any]] = []
        blocked_unverified = 0

        for idx, raw_claim in enumerate(claims):
            item = dict(raw_claim)
            text = str(item.get("text", "")).strip()
            confidence = float(item.get("confidence", 0.0))

            has_numbers = item.get("has_numbers")
            if has_numbers is None:
                has_numbers = bool(_NUMBER_CLAIM_RE.search(text) or _ANY_NUMBER_RE.search(text))
            else:
                has_numbers = bool(has_numbers)

            has_citation = item.get("has_citation")
            if has_citation is None:
                has_citation = bool(_CITATION_CLAIM_RE.search(text))
            else:
                has_citation = bool(has_citation)

            explicit_unverified = bool(item.get("unverified_external", False))
            has_unverified_marker = bool(_UNVERIFIED_MARKER_RE.search(text))

            # Kiểm tra cờ xác minh nguồn tường minh; nếu vắng mặt thì dựa vào source/provenance
            verified_flag: bool | None = None
            for key in ("verified_source", "source_verified", "verified", "has_verified_source"):
                if key in item and item[key] is not None:
                    verified_flag = bool(item[key])
                    break

            has_provenance = bool(item.get("source") or item.get("provenance"))
            if explicit_unverified or has_unverified_marker:
                is_verified = False
            elif verified_flag is not None:
                is_verified = verified_flag
            else:
                is_verified = has_provenance

            must_hold_unverified = explicit_unverified or (
                (has_numbers or has_citation) and not is_verified
            )

            tier = self.classify(confidence, unverified_external=must_hold_unverified)
            blocked_here = (
                must_hold_unverified
                and confidence >= self.auto_threshold
                and tier != TIER_AUTO_ACCEPT
            )
            if blocked_here:
                blocked_unverified += 1

            item.setdefault("claim_id", f"claim_{idx + 1}")
            item["has_numbers"] = has_numbers
            item["has_citation"] = has_citation
            item["verified_source"] = is_verified
            item["confidence"] = round(confidence, 4)
            item["tier"] = tier
            item["blocked_from_auto_accept"] = blocked_here

            if blocked_here:
                item["gate_reason"] = (
                    "Bị chặn tự động chấp nhận do mệnh đề có số liệu/trích dẫn chưa xác minh nguồn."
                )
            elif tier == TIER_REJECT_OR_HOLD:
                item["gate_reason"] = (
                    f"Độ tin cậy ({confidence:.2f}) thấp hơn ngưỡng giữ ({self.confirm_threshold:.2f})."
                )
            elif tier == TIER_NEEDS_CONFIRMATION:
                item["gate_reason"] = (
                    f"Cần xác nhận trước khi dùng (tin cậy {confidence:.2f} trong vùng [{self.confirm_threshold:.2f}, {self.auto_threshold:.2f}))."
                )
            else:
                item["gate_reason"] = "Đạt ngưỡng tự động chấp nhận và có nguồn xác minh."

            if tier == TIER_AUTO_ACCEPT:
                accepted.append(item)
            elif tier == TIER_NEEDS_CONFIRMATION:
                needs_confirmation.append(item)
            else:
                rejected.append(item)

        return {
            "accepted": accepted,
            "needs_confirmation": needs_confirmation,
            "rejected": rejected,
            "summary": {
                "total": len(claims),
                "accepted_count": len(accepted),
                "needs_confirmation_count": len(needs_confirmation),
                "rejected_count": len(rejected),
                "blocked_unverified_count": blocked_unverified,
            },
        }


# ---------------------------------------------------------------------------
# 3. Chọn lọc bằng chứng tinh gọn bằng MMR (Maximal Marginal Relevance)
# ---------------------------------------------------------------------------


def _tokenize_unicode(text: str) -> list[str]:
    """Tách token hỗ trợ tiếng Việt có dấu và ký hiệu số học cho fallback cosine."""
    return re.findall(r"(?u)\b\w+\b", text.lower())


def _bow_cosine_matrices(
    texts: list[str], query: str
) -> tuple[np.ndarray, np.ndarray]:
    """Tính tương đồng truy vấn và ma trận tương đồng từng đôi bằng Bag-of-Words cosine.

    Dùng làm fallback khi corpus quá ngắn hoặc TfidfVectorizer không lập được từ điển.
    """
    vocab: dict[str, int] = {}
    all_tokens = [_tokenize_unicode(t) for t in texts]
    query_tokens = _tokenize_unicode(query) if query.strip() else []

    for toks in all_tokens + ([query_tokens] if query_tokens else []):
        for tok in toks:
            if tok not in vocab:
                vocab[tok] = len(vocab)

    n_docs = len(texts)
    if not vocab:
        return np.zeros(n_docs, dtype=float), np.zeros((n_docs, n_docs), dtype=float)

    mat = np.zeros((n_docs, len(vocab)), dtype=float)
    for i, toks in enumerate(all_tokens):
        for tok in toks:
            mat[i, vocab[tok]] += 1.0
    norms = np.linalg.norm(mat, axis=1, keepdims=True)
    norms = np.where(norms == 0.0, 1.0, norms)
    mat_norm = mat / norms
    pairwise = np.clip(mat_norm @ mat_norm.T, 0.0, 1.0)

    if query_tokens:
        q_vec = np.zeros(len(vocab), dtype=float)
        for tok in query_tokens:
            q_vec[vocab[tok]] += 1.0
        q_norm = float(np.linalg.norm(q_vec))
        sim_q = np.clip(mat_norm @ (q_vec / q_norm), 0.0, 1.0) if q_norm > 0 else np.zeros(n_docs)
    else:
        centroid = mat_norm.mean(axis=0)
        c_norm = float(np.linalg.norm(centroid))
        sim_q = np.clip(mat_norm @ (centroid / c_norm), 0.0, 1.0) if c_norm > 0 else np.zeros(n_docs)

    return sim_q, pairwise


def _compute_similarity_matrices(
    texts: list[str], query: str
) -> tuple[np.ndarray, np.ndarray]:
    """Tính vector Sim(c_i, Q) và ma trận Sim(c_i, c_j) ưu tiên TF-IDF, có fallback BoW."""
    n_docs = len(texts)
    if n_docs == 0:
        return np.zeros(0, dtype=float), np.zeros((0, 0), dtype=float)

    # Corpus quá ngắn (< 2 đoạn hoặc quá ít từ) chuyển sang BoW cosine trực tiếp
    unique_tokens = {tok for t in texts for tok in _tokenize_unicode(t)}
    if n_docs < 2 or len(unique_tokens) < 3:
        return _bow_cosine_matrices(texts, query)

    try:
        vectorizer = TfidfVectorizer(
            lowercase=True,
            token_pattern=r"(?u)\b\w+\b",
            sublinear_tf=True,
            smooth_idf=True,
            norm="l2",
        )
        if query.strip():
            corpus = [query] + texts
            matrix = vectorizer.fit_transform(corpus)
            q_vec = matrix[0]
            doc_mat = matrix[1:]
            sim_q = np.asarray((doc_mat @ q_vec.T).toarray(), dtype=float).ravel()
        else:
            doc_mat = vectorizer.fit_transform(texts)
            centroid = np.asarray(doc_mat.mean(axis=0), dtype=float).ravel()
            c_norm = float(np.linalg.norm(centroid))
            if c_norm > 0.0:
                sim_q = np.asarray(doc_mat @ (centroid / c_norm), dtype=float).ravel()
            else:
                sim_q = np.zeros(n_docs, dtype=float)

        pairwise = np.asarray((doc_mat @ doc_mat.T).toarray(), dtype=float)
        return np.clip(sim_q, 0.0, 1.0), np.clip(pairwise, 0.0, 1.0)
    except ValueError:
        return _bow_cosine_matrices(texts, query)


def select_salient_evidence(
    chunks: list[EvidenceChunk],
    query: str,
    max_words: int = 500,
    min_confidence: float = DEFAULT_CONFIRM_THRESHOLD,
    lambda_mmr: float = 0.7,
    dedup_threshold: float = 0.90,
) -> list[EvidenceChunk]:
    """Chọn tập bằng chứng tinh gọn nhất bằng Maximal Marginal Relevance (MMR).

    Quy trình:
    1. Lọc bỏ các chunk có confidence < min_confidence hoặc văn bản rỗng.
    2. Tính Sim(c_i, Q) và Sim(c_i, c_j) qua TF-IDF cosine (fallback BoW cosine).
    3. Ở mỗi bước chọn đoạn còn lại vừa ngân sách `max_words` tối đa hóa:
         MMR(c_i) = lambda * Sim(c_i, Q) - (1 - lambda) * max_{c_j in S} Sim(c_i, c_j)
       đồng thời bỏ qua đoạn gần như trùng lặp hoàn toàn (max_sim >= dedup_threshold)
       để không lãng phí ngân sách từ.
    """
    if max_words <= 0 or not chunks:
        return []
    if not (0.0 <= lambda_mmr <= 1.0):
        raise ValueError(f"lambda_mmr phải nằm trong [0, 1], nhận được {lambda_mmr}")

    eligible: list[EvidenceChunk] = [
        chunk
        for chunk in chunks
        if chunk.text and chunk.text.strip() and float(chunk.confidence) >= float(min_confidence)
    ]
    if not eligible:
        return []

    texts = [chunk.text.strip() for chunk in eligible]
    word_counts = [len(t.split()) for t in texts]
    sim_to_query, pairwise_sim = _compute_similarity_matrices(texts, query or "")

    # Nếu không có query cụ thể, kết hợp nhẹ trọng số độ tin cậy & tín hiệu định lượng
    has_query = bool((query or "").strip())
    effective_rel = sim_to_query.copy()
    if not has_query:
        for i, chunk in enumerate(eligible):
            salience_bonus = 0.08 * int(chunk.has_numbers) + 0.08 * int(chunk.has_citation)
            effective_rel[i] = min(1.0, 0.5 * effective_rel[i] + 0.4 * chunk.confidence + salience_bonus)

    selected_indices: list[int] = []
    remaining = set(range(len(eligible)))
    used_words = 0

    while remaining:
        best_idx: int | None = None
        best_score = -math.inf

        # Duyệt các ứng viên còn vừa ngân sách từ
        candidates_to_drop: list[int] = []
        for idx in sorted(remaining):
            wc = word_counts[idx]
            if used_words + wc > max_words:
                candidates_to_drop.append(idx)
                continue

            if selected_indices:
                max_sim_selected = float(
                    max(pairwise_sim[idx, sel_idx] for sel_idx in selected_indices)
                )
                # Loại bỏ đoạn trùng lặp/gần trùng lặp để tránh lãng phí ngân sách ngữ cảnh
                if max_sim_selected >= dedup_threshold:
                    candidates_to_drop.append(idx)
                    continue
            else:
                max_sim_selected = 0.0

            mmr_score = lambda_mmr * float(effective_rel[idx]) - (1.0 - lambda_mmr) * max_sim_selected
            # Phá hòa ổn định theo độ tin cậy rồi đến chỉ số ban đầu
            if (
                mmr_score > best_score + 1e-12
                or (
                    best_idx is not None
                    and abs(mmr_score - best_score) <= 1e-12
                    and eligible[idx].confidence > eligible[best_idx].confidence
                )
            ):
                best_score = mmr_score
                best_idx = idx

        for drop_idx in candidates_to_drop:
            remaining.discard(drop_idx)

        if best_idx is None:
            break

        selected_indices.append(best_idx)
        remaining.discard(best_idx)
        used_words += word_counts[best_idx]

    result: list[EvidenceChunk] = []
    for idx in selected_indices:
        orig = eligible[idx]
        result.append(
            dataclasses.replace(
                orig,
                relevance_score=round(float(effective_rel[idx]), 4),
            )
        )
    return result


# ---------------------------------------------------------------------------
# 4. Nạp bộ luật thể loại từ mandatory_rules.toml (kèm fallback nội bộ)
# ---------------------------------------------------------------------------


def _default_rules_path() -> pathlib.Path:
    return pathlib.Path(__file__).resolve().parent.parent / "references" / "mandatory_rules.toml"


def _load_genre_lexicon(rules_path: pathlib.Path | None = None) -> tuple[dict[str, dict[str, Any]], bool]:
    """Nạp từ điển 13 thể loại, tự động bổ sung từ khóa từ mandatory_rules.toml nếu tồn tại."""
    lexicon: dict[str, dict[str, Any]] = {}
    for gid in CANONICAL_GENRES:
        base = DEFAULT_GENRE_SPECS[gid]
        lexicon[gid] = {
            "display_name": base["display_name"],
            "recommended_profile": base["recommended_profile"],
            "strong_keywords": list(base["strong_keywords"]),
            "keywords": list(base["keywords"]),
        }

    target = rules_path if rules_path is not None else _default_rules_path()
    loaded_external = False
    if target.is_file():
        try:
            with target.open("rb") as fh:
                data = tomllib.load(fh)
            genres_table = data.get("genres", {})
            if isinstance(genres_table, dict):
                loaded_external = True
                for gid in CANONICAL_GENRES:
                    entry = genres_table.get(gid)
                    if not isinstance(entry, dict):
                        continue
                    if entry.get("display_name"):
                        lexicon[gid]["display_name"] = str(entry["display_name"])
                    if entry.get("recommended_profile"):
                        lexicon[gid]["recommended_profile"] = str(entry["recommended_profile"])
                    ext_kws = entry.get("keywords", [])
                    if isinstance(ext_kws, list):
                        existing_low = {
                            k.lower()
                            for k in lexicon[gid]["strong_keywords"] + lexicon[gid]["keywords"]
                        }
                        for kw in ext_kws:
                            kw_s = str(kw).strip()
                            if not kw_s or kw_s.lower() in existing_low:
                                continue
                            # Cụm từ >= 2 từ hoặc từ khóa chuyên ngành dài xếp vào nhóm mạnh
                            if len(kw_s.split()) >= 2:
                                lexicon[gid]["strong_keywords"].append(kw_s)
                            else:
                                lexicon[gid]["keywords"].append(kw_s)
                            existing_low.add(kw_s.lower())
        except (OSError, tomllib.TOMLDecodeError):
            # Fallback an toàn về từ điển nội bộ nếu tệp TOML đang chỉnh sửa hoặc lỗi cú pháp
            loaded_external = False

    return lexicon, loaded_external


# ---------------------------------------------------------------------------
# 5. Đọc tài liệu đa định dạng & phát hiện trang hình vẽ cần soi PNG
# ---------------------------------------------------------------------------


def _estimate_text_noise_reliability(text: str, base_reliability: float) -> float:
    """Hạ độ tin cậy xuống mức noisy_text (0.55) nếu văn bản có dấu hiệu lỗi mã hóa/OCR."""
    stripped = text.strip()
    if not stripped:
        return SOURCE_RELIABILITY["noisy_text"]

    total_chars = len(stripped)
    bad_chars = stripped.count("\ufffd") + sum(
        1 for ch in stripped if ord(ch) < 32 and ch not in ("\n", "\r", "\t")
    )
    alnum_chars = sum(1 for ch in stripped if ch.isalnum())

    lines = [ln.strip() for ln in stripped.splitlines() if ln.strip()]
    tiny_lines = sum(1 for ln in lines if len(ln) <= 2)
    tiny_ratio = (tiny_lines / len(lines)) if len(lines) >= 8 else 0.0

    if (bad_chars / total_chars) > 0.01 or (alnum_chars / total_chars) < 0.35 or tiny_ratio > 0.45:
        return min(base_reliability, SOURCE_RELIABILITY["noisy_text"])
    return base_reliability


def _split_into_chunks(
    text: str,
    source: str,
    page: int | None,
    reliability: float,
    start_idx: int,
    max_chunk_words: int = 120,
) -> list[EvidenceChunk]:
    """Chia văn bản thành các EvidenceChunk hợp lý, giữ nguyên câu và gắn cờ số liệu/trích dẫn."""
    raw_paras = [p.strip() for p in re.split(r"\n\s*\n+", text) if p.strip()]
    if not raw_paras and text.strip():
        raw_paras = [text.strip()]

    chunks: list[EvidenceChunk] = []
    counter = start_idx

    for para in raw_paras:
        clean_para = re.sub(r"[ \t]+", " ", para).strip()
        words = clean_para.split()
        if not words:
            continue

        segments: list[str]
        if len(words) <= max_chunk_words:
            segments = [clean_para]
        else:
            # Tách đoạn dài theo câu để từng chunk đủ tinh gọn cho MMR
            sentences = re.split(r"(?<=[.!?])\s+", clean_para)
            segments = []
            buf: list[str] = []
            buf_words = 0
            for sent in sentences:
                sw = len(sent.split())
                if buf and buf_words + sw > max_chunk_words:
                    segments.append(" ".join(buf))
                    buf = [sent]
                    buf_words = sw
                else:
                    buf.append(sent)
                    buf_words += sw
            if buf:
                segments.append(" ".join(buf))

        for seg in segments:
            counter += 1
            has_nums = bool(_NUMBER_CLAIM_RE.search(seg) or _ANY_NUMBER_RE.search(seg))
            has_cit = bool(_CITATION_CLAIM_RE.search(seg))
            seg_rel = _estimate_text_noise_reliability(seg, reliability)

            # Tính điểm tin cậy chunk qua log-odds pooling
            signals: list[tuple[float, float]] = [(seg_rel, 1.0)]
            if len(seg.split()) >= 6:
                signals.append((0.62, 0.35))
            if _UNVERIFIED_MARKER_RE.search(seg):
                signals.append((0.20, 1.2))
            chunk_conf = combine_evidence_scores(signals)
            if reliability <= SOURCE_RELIABILITY["diagram_label"] + 0.05:
                chunk_conf = min(chunk_conf, DIAGRAM_TEXT_CONFIDENCE_CAP)

            chunks.append(
                EvidenceChunk(
                    chunk_id=f"{pathlib.Path(source).stem}_c{counter}",
                    text=seg,
                    source=source,
                    page=page,
                    has_numbers=has_nums,
                    has_citation=has_cit,
                    extraction_reliability=round(seg_rel, 4),
                    confidence=round(chunk_conf, 4),
                    relevance_score=0.0,
                )
            )
    return chunks


def _prescan_pdf_repeated_images(pdf_doc: fitz.Document) -> set[tuple[float, float, float, float]]:
    """Quét trước toàn bộ trang PDF để nhận diện ảnh lặp ở cùng vị trí (logo header/watermark).

    Vì sao cần quét trước trên toàn tài liệu:
    - Nhiều đề thi và rubric đóng logo nhỏ hoặc biểu trưng lặp lại ở góc trên mỗi trang.
    - Nếu chỉ xét đơn lẻ từng trang, logo lặp này sẽ làm giảm độ tin cậy của toàn bộ
      tài liệu xuống < 0.45 và chặn sạch bằng chứng MMR.
    """
    page_count = len(pdf_doc)
    if page_count < 3:
        return set()

    bbox_pages: dict[tuple[float, float, float, float], set[int]] = {}
    for page_idx, page in enumerate(pdf_doc):
        w = float(page.rect.width)
        h = float(page.rect.height)
        if w <= 0.0 or h <= 0.0:
            continue
        for img in page.get_images(full=True):
            xref = img[0]
            try:
                rects = page.get_image_rects(xref)
            except Exception:
                rects = []
            for r in rects:
                norm = (
                    round(float(r.x0) / w, 2),
                    round(float(r.y0) / h, 2),
                    round(float(r.x1) / w, 2),
                    round(float(r.y1) / h, 2),
                )
                bbox_pages.setdefault(norm, set()).add(page_idx)

    repeated: set[tuple[float, float, float, float]] = set()
    for norm, pages_seen in bbox_pages.items():
        n_seen = len(pages_seen)
        if n_seen >= 3 or (page_count >= 4 and (n_seen / page_count) >= 0.50):
            repeated.add(norm)
    return repeated


def _is_rounded_box_frame(drawing: dict[str, Any]) -> bool:
    """Nhận diện khung hộp bo góc trang trí (như tcolorbox LaTeX) để không gắn cờ nhầm là hình vẽ.

    Khung hộp bo góc gồm các cạnh thẳng ngang/dọc (không có đoạn chéo) nối bởi 1..4 cung bo
    góc nhỏ so với kích thước khung, khác hẳn hình tròn, đồ thị hoặc sơ đồ mạch điện.
    """
    items = drawing.get("items", [])
    if not items:
        return False

    rect = drawing.get("rect")
    box_w = float(getattr(rect, "width", 0.0)) if rect is not None else 0.0
    box_h = float(getattr(rect, "height", 0.0)) if rect is not None else 0.0
    max_dim = max(box_w, box_h)
    if max_dim <= 0.0:
        return False

    line_count = 0
    curve_count = 0
    for item in items:
        if not item:
            continue
        op = item[0]
        if op == "l" and len(item) >= 3:
            p1, p2 = item[1], item[2]
            dx = abs(float(getattr(p1, "x", 0.0)) - float(getattr(p2, "x", 0.0)))
            dy = abs(float(getattr(p1, "y", 0.0)) - float(getattr(p2, "y", 0.0)))
            if dx > 2.0 and dy > 2.0:
                return False
            line_count += 1
        elif op == "c" and len(item) >= 5:
            curve_count += 1
            xs = [float(getattr(pt, "x", 0.0)) for pt in item[1:5]]
            ys = [float(getattr(pt, "y", 0.0)) for pt in item[1:5]]
            c_span = max(max(xs) - min(xs), max(ys) - min(ys))
            # Cung bo góc phải nhỏ đáng kể so với khung hộp (tránh lọc nhầm hình tròn/cung hình học)
            if c_span > 0.22 * max_dim:
                return False
        elif op != "re":
            return False

    return line_count >= 2 and 1 <= curve_count <= 4


def _analyze_pdf_page_diagrams(
    page: fitz.Page,
    source: str,
    page_no: int,
    page_text: str,
    repeated_bboxes: set[tuple[float, float, float, float]] | None = None,
) -> dict[str, Any] | None:
    """Phát hiện trang PDF chứa hình vẽ vector phức tạp hoặc ảnh nội dung cần soi PNG bằng mắt.

    Vì sao phải lọc ảnh trang trí/logo lặp và đường kẻ đầu/chân trang:
    - Logo nhỏ (< 2.5% diện tích trang) hoặc ảnh lặp trên >= 3 trang / >= 50% số trang là
      thành phần trang trí, không phải sơ đồ bài làm.
    - Đường kẻ ngang bảng `booktabs`, đường kẻ đầu/chân trang (12% trên/dưới) hoặc khung
      hộp bo góc `tcolorbox` không làm hỏng lớp chữ số; chỉ trang có ảnh nội dung thật hoặc
      đồ họa vector phức tạp (như mạch điện TikZ, hình học nhiều nét cong/chéo) mới bị hạ
      độ tin cậy text < 0.45 và đưa vào `diagram_pages_requiring_vision`.
    """
    w = float(page.rect.width)
    h = float(page.rect.height)
    page_area = max(1.0, w * h)
    rep_set = repeated_bboxes or set()

    images = page.get_images(full=True)
    content_image_count = 0
    for img in images:
        xref = img[0]
        try:
            rects = page.get_image_rects(xref)
        except Exception:
            rects = []
        if rects:
            for r in rects:
                r_w = max(0.0, min(float(r.x1), w) - max(float(r.x0), 0.0))
                r_h = max(0.0, min(float(r.y1), h) - max(float(r.y0), 0.0))
                area_ratio = (r_w * r_h) / page_area
                norm = (
                    round(float(r.x0) / w, 2) if w > 0 else 0.0,
                    round(float(r.y0) / h, 2) if h > 0 else 0.0,
                    round(float(r.x1) / w, 2) if w > 0 else 0.0,
                    round(float(r.y1) / h, 2) if h > 0 else 0.0,
                )
                if area_ratio < DECORATIVE_IMAGE_AREA_RATIO or norm in rep_set:
                    continue
                content_image_count += 1
        else:
            # Fallback khi PDF không trả về image rect: bỏ qua ảnh biểu trưng quá nhỏ
            width = img[2] if len(img) > 2 else 0
            height = img[3] if len(img) > 3 else 0
            if width >= 64 and height >= 64:
                content_image_count += 1

    drawings = page.get_drawings()
    top_band_y = HEADER_FOOTER_BAND_RATIO * h
    bottom_band_y = (1.0 - HEADER_FOOTER_BAND_RATIO) * h

    body_drawing_count = 0
    curve_count = 0
    diagonal_count = 0
    total_primitives = 0

    for drawing in drawings:
        dr = drawing.get("rect")
        if dr is not None and (float(dr.y1) <= top_band_y or float(dr.y0) >= bottom_band_y):
            continue
        if _is_rounded_box_frame(drawing):
            continue

        body_drawing_count += 1
        for item in drawing.get("items", []):
            if not item:
                continue
            op = item[0]
            total_primitives += 1
            if op == "c":
                curve_count += 1
            elif op == "l" and len(item) >= 3:
                p1, p2 = item[1], item[2]
                dx = abs(float(getattr(p1, "x", 0.0)) - float(getattr(p2, "x", 0.0)))
                dy = abs(float(getattr(p1, "y", 0.0)) - float(getattr(p2, "y", 0.0)))
                if dx > 2.0 and dy > 2.0:
                    diagonal_count += 1
            elif op == "qu":
                diagonal_count += 1

    word_count = len(page_text.split())
    has_images = content_image_count > 0
    is_sparse_cover = word_count < 30 and body_drawing_count < 10 and diagonal_count == 0
    is_complex_vector = (not is_sparse_cover) and (
        body_drawing_count >= 15 or (curve_count + diagonal_count) >= 6
    )

    if not (has_images or is_complex_vector):
        return None

    # Tính độ tin cậy text trên trang có sơ đồ (bắt buộc < 0.45)
    signals: list[tuple[float, float]] = [(SOURCE_RELIABILITY["diagram_label"], 1.0)]
    reasons: list[str] = []
    if has_images:
        signals.append((0.35, 0.6))
        reasons.append(f"Phát hiện {content_image_count} ảnh nội dung trên trang {page_no}.")
    if curve_count >= 1:
        signals.append((0.38, 0.5))
        reasons.append(f"Phát hiện {curve_count} đường cong vector (hình tròn/cung/đồ thị).")
    if diagonal_count >= 2:
        signals.append((0.36, 0.5))
        reasons.append(f"Phát hiện {diagonal_count} đoạn thẳng chéo (hình học/mũi tên/sơ đồ).")
    if body_drawing_count >= 15 and curve_count == 0 and diagonal_count < 2:
        signals.append((0.40, 0.5))
        reasons.append(
            f"Phát hiện cụm vector phức tạp ({body_drawing_count} khối vẽ, {total_primitives} phần tử)."
        )

    raw_conf = combine_evidence_scores(signals)
    text_confidence = min(raw_conf, DIAGRAM_TEXT_CONFIDENCE_CAP)

    return {
        "source": source,
        "page": page_no,
        "image_count": content_image_count,
        "drawing_count": body_drawing_count,
        "curve_count": curve_count,
        "diagonal_line_count": diagonal_count,
        "primitive_count": total_primitives,
        "text_confidence": round(text_confidence, 4),
        "tier": TIER_REJECT_OR_HOLD,
        "requires_vision_png": True,
        "recommended_action": (
            "Bắt buộc xuất trang PDF sang PNG bằng PyMuPDF (fitz, >= 150 DPI) và kiểm tra "
            "bằng mắt thường trước khi đọc ký hiệu, cực nguồn, hướng mũi tên hoặc nhãn hình vẽ."
        ),
        "reasons": reasons,
    }


def _read_pdf(path: pathlib.Path, role: str) -> _ParsedDocument:
    """Đọc tệp PDF bằng PyMuPDF + pdfplumber, nhận diện trang sơ đồ và bảng biểu."""
    source = path.name
    chunks: list[EvidenceChunk] = []
    tables: list[dict[str, Any]] = []
    diagram_pages: list[dict[str, Any]] = []
    page_texts: list[str] = []
    reliabilities: list[float] = []

    pdf_doc = fitz.open(path)
    try:
        page_count = len(pdf_doc)
        repeated_bboxes = _prescan_pdf_repeated_images(pdf_doc)
        for idx, page in enumerate(pdf_doc):
            page_no = idx + 1
            txt = page.get_text("text") or ""
            page_texts.append(txt)

            diag_info = _analyze_pdf_page_diagrams(
                page, source, page_no, txt, repeated_bboxes=repeated_bboxes
            )
            if diag_info is not None:
                diagram_pages.append(diag_info)
                page_rel = SOURCE_RELIABILITY["diagram_label"]
            else:
                page_rel = _estimate_text_noise_reliability(txt, SOURCE_RELIABILITY["pdf_digital"])
            reliabilities.append(page_rel)

            if txt.strip():
                chunks.extend(
                    _split_into_chunks(
                        text=txt,
                        source=source,
                        page=page_no,
                        reliability=page_rel,
                        start_idx=len(chunks),
                    )
                )
    finally:
        pdf_doc.close()

    # Trích bảng biểu cấu trúc bằng pdfplumber (có bảo vệ lỗi để không vỡ trên PDF đặc biệt)
    try:
        with pdfplumber.open(path) as plumber_pdf:
            for idx, p_page in enumerate(plumber_pdf.pages):
                page_no = idx + 1
                extracted_tables = p_page.extract_tables() or []
                for tbl in extracted_tables:
                    cleaned_rows = [
                        [str(cell or "").strip() for cell in row]
                        for row in tbl
                        if row and any(str(cell or "").strip() for cell in row)
                    ]
                    if cleaned_rows:
                        tables.append(
                            {
                                "source": source,
                                "page": page_no,
                                "reliability": SOURCE_RELIABILITY["pdf_table"],
                                "rows": cleaned_rows,
                            }
                        )
    except Exception:
        # Không bỏ qua hoàn toàn mà vẫn giữ text đã trích bằng fitz
        pass

    # Độ tin cậy tổng thể của văn bản tệp PDF (trung vị các trang không bị che bởi hình vẽ nếu có)
    non_diag_rels = [r for r in reliabilities if r > SOURCE_RELIABILITY["diagram_label"]]
    doc_rel = float(np.median(non_diag_rels)) if non_diag_rels else (
        float(np.median(reliabilities)) if reliabilities else SOURCE_RELIABILITY["pdf_digital"]
    )

    return _ParsedDocument(
        source=source,
        role=role,
        extension=".pdf",
        text="\n\n".join(page_texts),
        reliability=doc_rel,
        page_count=page_count,
        chunks=chunks,
        tables=tables,
        xml_specs={},
        diagram_pages=diagram_pages,
    )


def _detect_paper_name(width_cm: float, height_cm: float) -> str:
    """Ánh xạ kích thước trang (cm) sang chuẩn khổ giấy phổ biến."""
    w, h = sorted((width_cm, height_cm))
    if abs(w - 21.0) <= 0.35 and abs(h - 29.7) <= 0.35:
        return "A4"
    if abs(w - 21.59) <= 0.35 and abs(h - 27.94) <= 0.35:
        return "Letter"
    if abs(w - 14.8) <= 0.35 and abs(h - 21.0) <= 0.35:
        return "A5"
    if abs(w - 29.7) <= 0.4 and abs(h - 42.0) <= 0.4:
        return "A3"
    return f"{round(width_cm, 2)}x{round(height_cm, 2)}cm"


def _find_normal_style(doc: Any) -> Any | None:
    """Tìm style Normal an toàn qua duyệt doc.styles để tránh UserWarning của python-docx.

    Vì sao không gọi trực tiếp doc.styles['Normal']:
    - Trên các tệp .docx sinh từ mẫu bản địa hóa (tên style khác 'Normal' nhưng style_id='Normal'),
      python-docx fallback sang tra cứu theo style_id và phát UserWarning deprecated.
    - Duyệt danh sách doc.styles ưu tiên khớp name trước rồi mới fallback style_id giúp đạt
      0 UserWarning trên mọi tệp .docx thực tế.
    """
    fallback_by_id = None
    for style in doc.styles:
        name = getattr(style, "name", None)
        if isinstance(name, str) and name.strip().lower() == "normal":
            return style
        sid = getattr(style, "style_id", None)
        if fallback_by_id is None and isinstance(sid, str) and sid.strip().lower() == "normal":
            fallback_by_id = style
    return fallback_by_id


def _collect_paragraph_formatting(
    para: Any,
    font_counts: dict[str, int],
    size_counts: dict[float, int],
    spacing_counts: dict[float, int],
) -> None:
    """Thu thập thống kê font, cỡ chữ và giãn dòng từ các run có nội dung trong đoạn."""
    ls = para.paragraph_format.line_spacing
    if isinstance(ls, (int, float)) and 0.8 <= float(ls) <= 3.0:
        rls = round(float(ls), 2)
        spacing_counts[rls] = spacing_counts.get(rls, 0) + 1
    for run in para.runs:
        if not run.text.strip():
            continue
        if run.font.name:
            font_counts[run.font.name] = font_counts.get(run.font.name, 0) + 1
        if run.font.size is not None:
            sz = round(run.font.size.pt, 1)
            size_counts[sz] = size_counts.get(sz, 0) + 1


def _extract_docx_table_recursive(
    table: Any,
    source: str,
    seen_tcs: set[Any],
    tables_out: list[dict[str, Any]],
    cell_para_lines: list[str],
    tbl_font_counts: dict[str, int],
    tbl_size_counts: dict[float, int],
    tbl_spacing_counts: dict[float, int],
) -> None:
    """Trích đệ quy nội dung bảng Word (kể cả bảng lồng nhau), khử trùng lặp ô gộp theo _tc.

    Vì sao khử trùng lặp theo phần tử XML `cell._tc`:
    - Với ô gộp ngang/dọc (gridSpan/vMerge), python-docx lặp lại cùng `<w:tc>` nhiều lần
      trong `row.cells`. Kiểm soát tập `seen_tcs` đảm bảo mỗi đoạn văn/khối mã nguồn trong ô
      chỉ trích đúng một lần, đồng thời đệ quy `cell.tables` không bỏ sót bảng lồng nhau.
    """
    rows: list[list[str]] = []
    nested_tables: list[Any] = []

    for row in table.rows:
        row_cells: list[str] = []
        row_seen_tcs: set[Any] = set()
        for cell in row.cells:
            tc = cell._tc
            # Khử lặp ô gộp ngang trong cùng hàng nhưng vẫn giữ thẳng hàng chỉ số cột cho bảng rubric
            if tc in row_seen_tcs:
                row_cells.append("")
                continue
            row_seen_tcs.add(tc)

            direct_lines = [p.text.strip() for p in cell.paragraphs if p.text.strip()]
            row_cells.append(" ".join(direct_lines).strip())

            # Mỗi ô vật lý <w:tc> chỉ thu thập đoạn văn, khối code và bảng con đúng một lần
            if tc not in seen_tcs:
                seen_tcs.add(tc)
                for para in cell.paragraphs:
                    _collect_paragraph_formatting(
                        para, tbl_font_counts, tbl_size_counts, tbl_spacing_counts
                    )
                    txt = para.text.strip()
                    if txt:
                        cell_para_lines.append(txt)
                for sub_tbl in cell.tables:
                    nested_tables.append(sub_tbl)

        if any(row_cells):
            rows.append(row_cells)

    if rows:
        tables_out.append(
            {
                "source": source,
                "page": None,
                "table_index": len(tables_out) + 1,
                "reliability": SOURCE_RELIABILITY["docx_xml_table"],
                "rows": rows,
            }
        )

    for sub_tbl in nested_tables:
        _extract_docx_table_recursive(
            table=sub_tbl,
            source=source,
            seen_tcs=seen_tcs,
            tables_out=tables_out,
            cell_para_lines=cell_para_lines,
            tbl_font_counts=tbl_font_counts,
            tbl_size_counts=tbl_size_counts,
            tbl_spacing_counts=tbl_spacing_counts,
        )


def _read_docx(path: pathlib.Path, role: str) -> _ParsedDocument:
    """Đọc tệp .docx lấy nội dung văn bản, mọi bảng (kể cả lồng nhau) và thông số định dạng XML."""
    source = path.name
    doc = docx.Document(str(path))

    xml_specs: dict[str, dict[str, Any]] = {}
    if doc.sections:
        sec = doc.sections[0]
        if sec.page_width and sec.page_height:
            w_cm = round(sec.page_width.cm, 2)
            h_cm = round(sec.page_height.cm, 2)
            xml_specs["paper_size"] = {
                "value": _detect_paper_name(w_cm, h_cm),
                "reliability": SOURCE_RELIABILITY["docx_xml_table"],
                "provenance": {"source": source, "location": "section[0].page_size"},
            }
        if all(
            m is not None
            for m in (sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin)
        ):
            xml_specs["margins"] = {
                "value": {
                    "top_cm": round(sec.top_margin.cm, 2),
                    "bottom_cm": round(sec.bottom_margin.cm, 2),
                    "left_cm": round(sec.left_margin.cm, 2),
                    "right_cm": round(sec.right_margin.cm, 2),
                },
                "reliability": SOURCE_RELIABILITY["docx_xml_table"],
                "provenance": {"source": source, "location": "section[0].margins"},
            }

    # Đọc font, cỡ chữ và giãn dòng từ style Normal (không gây UserWarning) và các run thân bài
    font_counts: dict[str, int] = {}
    size_counts: dict[float, int] = {}
    spacing_counts: dict[float, int] = {}

    normal_style = _find_normal_style(doc)
    if normal_style is not None:
        if normal_style.font.name:
            font_counts[normal_style.font.name] = font_counts.get(normal_style.font.name, 0) + 2
        if normal_style.font.size is not None:
            sz = round(normal_style.font.size.pt, 1)
            size_counts[sz] = size_counts.get(sz, 0) + 2
        if normal_style.paragraph_format.line_spacing is not None:
            ls = normal_style.paragraph_format.line_spacing
            if isinstance(ls, (int, float)) and 0.8 <= float(ls) <= 3.0:
                rls = round(float(ls), 2)
                spacing_counts[rls] = spacing_counts.get(rls, 0) + 2

    para_texts: list[str] = []
    for para in doc.paragraphs:
        txt = para.text.strip()
        if txt:
            para_texts.append(txt)
        _collect_paragraph_formatting(para, font_counts, size_counts, spacing_counts)

    # Trích toàn bộ bảng từ .docx (kể cả bảng lồng nhau, khử trùng lặp ô gộp bằng _tc)
    tables: list[dict[str, Any]] = []
    cell_para_lines: list[str] = []
    seen_tcs: set[Any] = set()
    tbl_font_counts: dict[str, int] = {}
    tbl_size_counts: dict[float, int] = {}
    tbl_spacing_counts: dict[float, int] = {}

    for table in doc.tables:
        _extract_docx_table_recursive(
            table=table,
            source=source,
            seen_tcs=seen_tcs,
            tables_out=tables,
            cell_para_lines=cell_para_lines,
            tbl_font_counts=tbl_font_counts,
            tbl_size_counts=tbl_size_counts,
            tbl_spacing_counts=tbl_spacing_counts,
        )

    # Thu thập thêm tiêu đề trang (header) nếu có bảng/nhãn phiếu bài tập, tránh trùng lặp
    header_lines: list[str] = []
    seen_hdr_texts: set[str] = set()
    for s_idx, sec in enumerate(doc.sections):
        for hf in (sec.header, sec.first_page_header):
            if s_idx > 0 and getattr(hf, "is_linked_to_previous", False):
                continue
            for para in hf.paragraphs:
                htxt = para.text.strip()
                if htxt and htxt not in seen_hdr_texts:
                    seen_hdr_texts.add(htxt)
                    header_lines.append(htxt)
            for htbl in hf.tables:
                _extract_docx_table_recursive(
                    table=htbl,
                    source=source,
                    seen_tcs=seen_tcs,
                    tables_out=tables,
                    cell_para_lines=header_lines,
                    tbl_font_counts=tbl_font_counts,
                    tbl_size_counts=tbl_size_counts,
                    tbl_spacing_counts=tbl_spacing_counts,
                )

    # Dùng thống kê định dạng từ bảng làm fallback khi tệp .docx chỉ gồm bảng
    if not font_counts and tbl_font_counts:
        font_counts = tbl_font_counts
    if not size_counts and tbl_size_counts:
        size_counts = tbl_size_counts
    if not spacing_counts and tbl_spacing_counts:
        spacing_counts = tbl_spacing_counts

    if font_counts:
        top_font = max(font_counts.items(), key=lambda kv: kv[1])[0]
        xml_specs["font_family"] = {
            "value": top_font,
            "reliability": SOURCE_RELIABILITY["docx_xml"],
            "provenance": {"source": source, "location": "docx.styles/runs"},
        }
    if size_counts:
        top_size = max(size_counts.items(), key=lambda kv: kv[1])[0]
        xml_specs["font_size_pt"] = {
            "value": top_size,
            "reliability": SOURCE_RELIABILITY["docx_xml"],
            "provenance": {"source": source, "location": "docx.styles/runs"},
        }
    if spacing_counts:
        top_spacing = max(spacing_counts.items(), key=lambda kv: kv[1])[0]
        xml_specs["line_spacing"] = {
            "value": top_spacing,
            "reliability": SOURCE_RELIABILITY["docx_xml"],
            "provenance": {"source": source, "location": "docx.paragraph_format"},
        }

    text_blocks: list[str] = []
    if header_lines:
        text_blocks.append("\n".join(header_lines))
    if para_texts:
        text_blocks.append("\n\n".join(para_texts))
    if cell_para_lines:
        text_blocks.append("\n".join(cell_para_lines))
    full_text = "\n\n".join(text_blocks)

    chunks = _split_into_chunks(
        text="\n\n".join(para_texts),
        source=source,
        page=None,
        reliability=SOURCE_RELIABILITY["docx_xml"],
        start_idx=0,
    )
    if cell_para_lines:
        chunks.extend(
            _split_into_chunks(
                text="\n".join(cell_para_lines),
                source=source,
                page=None,
                reliability=SOURCE_RELIABILITY["docx_xml_table"],
                start_idx=len(chunks),
            )
        )

    return _ParsedDocument(
        source=source,
        role=role,
        extension=".docx",
        text=full_text,
        reliability=SOURCE_RELIABILITY["docx_xml"],
        page_count=None,
        chunks=chunks,
        tables=tables,
        xml_specs=xml_specs,
        diagram_pages=[],
    )


def _extract_markdown_tables(text: str, source: str, reliability: float) -> list[dict[str, Any]]:
    """Tách các bảng Markdown (dạng `| c1 | c2 |`) phục vụ kiểm tổng điểm rubric."""
    tables: list[dict[str, Any]] = []
    lines = text.splitlines()
    current_rows: list[list[str]] = []
    sep_re = re.compile(r"^\s*\|?[\s:-]+(?:\|[\s:-]+)+\|?\s*$")

    for line in lines:
        if "|" in line and line.strip().startswith("|"):
            if sep_re.match(line):
                continue
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if any(cells):
                current_rows.append(cells)
        else:
            if len(current_rows) >= 2:
                tables.append(
                    {
                        "source": source,
                        "page": None,
                        "reliability": reliability,
                        "rows": current_rows,
                    }
                )
            current_rows = []

    if len(current_rows) >= 2:
        tables.append(
            {
                "source": source,
                "page": None,
                "reliability": reliability,
                "rows": current_rows,
            }
        )
    return tables


def _read_text(path: pathlib.Path, role: str) -> _ParsedDocument:
    """Đọc tệp .txt / .md với cơ chế fallback mã hóa an toàn."""
    source = path.name
    raw_bytes = path.read_bytes()
    text = ""
    for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue

    rel = _estimate_text_noise_reliability(text, SOURCE_RELIABILITY["plain_text"])
    chunks = _split_into_chunks(
        text=text,
        source=source,
        page=None,
        reliability=rel,
        start_idx=0,
    )
    tables = _extract_markdown_tables(text, source, rel)

    return _ParsedDocument(
        source=source,
        role=role,
        extension=path.suffix.lower(),
        text=text,
        reliability=rel,
        page_count=None,
        chunks=chunks,
        tables=tables,
        xml_specs={},
        diagram_pages=[],
    )


def _read_document(path_str: str, role: str = "input") -> _ParsedDocument:
    """Bộ điều phối đọc tệp đầu vào hỗ trợ .pdf, .docx, .txt, .md."""
    path = pathlib.Path(path_str)
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp đầu vào: {path_str}")
    ext = path.suffix.lower()
    if ext == ".pdf":
        return _read_pdf(path, role=role)
    if ext == ".docx":
        return _read_docx(path, role=role)
    if ext in (".txt", ".md"):
        return _read_text(path, role=role)
    raise ValueError(
        f"Định dạng không được hỗ trợ: '{ext}' (chỉ hỗ trợ .pdf, .docx, .txt, .md)."
    )


# ---------------------------------------------------------------------------
# 6. Nhận diện ngôn ngữ & thể loại (Softmax hậu nghiệm top-3 trên 13 thể loại)
# ---------------------------------------------------------------------------


def _detect_language(docs: list[_ParsedDocument], gate: InformationGate) -> ExtractedField:
    """Nhận diện ngôn ngữ tài liệu ('vi', 'en', hoặc 'bilingual') kèm điểm tin cậy."""
    combined = "\n".join(d.text for d in docs).strip()
    if not combined:
        return ExtractedField(
            name="detected_language",
            value="unknown",
            confidence=0.0,
            tier=TIER_REJECT_OR_HOLD,
            provenance=[{"source": d.source} for d in docs],
            reasons=["Không có nội dung văn bản để nhận diện ngôn ngữ."],
        )

    tokens = _tokenize_unicode(combined)
    alpha_chars = sum(1 for ch in combined if ch.isalpha())
    vi_diacritics = len(_VI_DIACRITICS_RE.findall(combined))
    diacritic_ratio = (vi_diacritics / alpha_chars) if alpha_chars > 0 else 0.0

    vi_hits = sum(1 for tok in tokens if tok in _VI_STOPWORDS)
    en_hits = sum(1 for tok in tokens if tok in _EN_STOPWORDS)
    total_hits = vi_hits + en_hits

    # Phân loại theo câu để tránh hiểu nhầm thuật ngữ tiếng Anh kỹ thuật trong bài tiếng Việt là song ngữ
    sentences = [s.strip() for s in re.split(r"[.!?\n]+", combined) if len(s.strip().split()) >= 4]
    vi_sents = 0
    en_sents = 0
    for sent in sentences:
        s_toks = _tokenize_unicode(sent)
        has_vi_mark = bool(_VI_DIACRITICS_RE.search(sent))
        s_en = sum(1 for t in s_toks if t in _EN_STOPWORDS)
        s_vi = sum(1 for t in s_toks if t in _VI_STOPWORDS)
        if has_vi_mark or s_vi > s_en:
            vi_sents += 1
        elif s_en >= 2 and not has_vi_mark:
            en_sents += 1

    doc_rel = float(np.mean([d.reliability for d in docs])) if docs else SOURCE_RELIABILITY["plain_text"]
    reasons: list[str] = []

    if vi_sents > 0 and en_sents > 0 and min(vi_sents, en_sents) / max(1, vi_sents + en_sents) >= 0.30:
        lang = "bilingual"
        lexical_strength = 0.78
        reasons.append(
            f"Phát hiện song ngữ Việt-Anh ({vi_sents} câu tiếng Việt, {en_sents} câu tiếng Anh)."
        )
    elif diacritic_ratio >= 0.035 or (vi_hits > en_hits and vi_hits >= 2):
        lang = "vi"
        lexical_strength = min(0.95, 0.72 + diacritic_ratio * 2.0 + (0.08 if vi_hits >= 5 else 0.0))
        reasons.append(
            f"Tỷ lệ ký tự có dấu tiếng Việt = {diacritic_ratio:.2%}, từ chức năng Việt = {vi_hits}."
        )
    elif en_hits >= 2 or (alpha_chars >= 20 and diacritic_ratio < 0.01):
        lang = "en"
        en_ratio = (en_hits / total_hits) if total_hits > 0 else 0.7
        lexical_strength = min(0.94, 0.68 + 0.22 * en_ratio)
        reasons.append(
            f"Văn bản tiếng Anh chiếm ưu thế (từ chức năng Anh = {en_hits}, dấu tiếng Việt = {vi_diacritics})."
        )
    else:
        lang = "unknown"
        lexical_strength = 0.35
        reasons.append("Nội dung quá ngắn hoặc thiếu dấu hiệu ngôn ngữ đặc trưng.")

    length_signal = 0.72 if len(tokens) >= 25 else (0.58 if len(tokens) >= 8 else 0.42)
    confidence = combine_evidence_scores(
        [
            (doc_rel, 0.7),
            (lexical_strength, 1.0),
            (length_signal, 0.4),
        ]
    )
    if lang == "unknown":
        confidence = min(confidence, 0.45)

    return ExtractedField(
        name="detected_language",
        value=lang,
        confidence=round(confidence, 4),
        tier=gate.classify(confidence),
        provenance=[{"source": d.source, "reliability": round(d.reliability, 4)} for d in docs],
        reasons=reasons,
    )


def _count_keyword_hits(text_lower: str, keyword: str) -> int:
    """Đếm số lần khớp từ khóa theo ranh giới từ để tránh khớp nhầm chuỗi con."""
    kw = keyword.strip().lower()
    if not kw:
        return 0
    pattern = r"(?<!\w)" + re.escape(kw) + r"(?!\w)"
    return len(re.findall(pattern, text_lower))


def _detect_genre(
    docs: list[_ParsedDocument],
    gate: InformationGate,
    rules_path: pathlib.Path | None = None,
) -> ExtractedField:
    """Phân loại thể loại trên 13 genre_id chuẩn và tính xác suất hậu nghiệm softmax top-3."""
    lexicon, loaded_external = _load_genre_lexicon(rules_path)
    combined = "\n\n".join(d.text for d in docs).strip()
    if not combined:
        uniform = round(1.0 / len(CANONICAL_GENRES), 4)
        top3 = [
            {
                "genre_id": gid,
                "display_name": lexicon[gid]["display_name"],
                "probability": uniform,
                "raw_score": 0.0,
                "matched_keywords": [],
            }
            for gid in CANONICAL_GENRES[:3]
        ]
        return ExtractedField(
            name="detected_genre",
            value="unknown",
            confidence=0.0,
            tier=TIER_REJECT_OR_HOLD,
            provenance=[{"source": d.source} for d in docs],
            reasons=["Không có nội dung văn bản để nhận diện thể loại."],
            top_candidates=top3,
        )

    text_lower = combined.lower()
    # Phần tiêu đề / mở đầu (~400 ký tự đầu của mỗi tài liệu) mang trọng số ngữ cảnh cao hơn
    header_lower = "\n".join(d.text[:400].lower() for d in docs)

    raw_scores: dict[str, float] = {}
    matched_map: dict[str, list[str]] = {}

    for gid in CANONICAL_GENRES:
        spec = lexicon[gid]
        score = 0.0
        matched: list[str] = []

        for kw in spec["strong_keywords"]:
            cnt = _count_keyword_hits(text_lower, kw)
            if cnt > 0:
                matched.append(kw)
                # Giảm dần theo log(1 + cnt) để tránh lặp 1 từ khóa lấn át toàn bộ bài
                score += 2.6 * (1.0 + 0.35 * math.log1p(cnt - 1))
                if _count_keyword_hits(header_lower, kw) > 0:
                    score += 1.4

        for kw in spec["keywords"]:
            cnt = _count_keyword_hits(text_lower, kw)
            if cnt > 0:
                matched.append(kw)
                score += 1.2 * (1.0 + 0.30 * math.log1p(cnt - 1))
                if _count_keyword_hits(header_lower, kw) > 0:
                    score += 0.6

        # Tín hiệu mẫu số hiệu thực hành liền chữ (như Lab01, Lab_05, Tuần 03) cho lab_report
        if gid == "lab_report":
            if re.search(r"(?<!\w)lab[\s_-]*\d+(?!\w)", text_lower) and "lab_numbered" not in matched:
                matched.append("lab_numbered")
                score += 1.8
                if re.search(r"(?<!\w)lab[\s_-]*\d+(?!\w)", header_lower):
                    score += 0.8
            if re.search(r"(?<!\w)tuần\s*\d+(?!\w)", text_lower) and "tuần_số" not in matched:
                matched.append("tuần_số")
                score += 1.5
                if re.search(r"(?<!\w)tuần\s*\d+(?!\w)", header_lower):
                    score += 0.7

        raw_scores[gid] = score
        matched_map[gid] = matched

    # Chuẩn hóa xác suất hậu nghiệm bằng softmax có nhiệt độ tau = 2.4
    tau = 2.4
    score_arr = np.array([raw_scores[gid] for gid in CANONICAL_GENRES], dtype=float)
    shifted = (score_arr - float(score_arr.max())) / tau
    exp_vals = np.exp(shifted)
    probs = exp_vals / float(exp_vals.sum())

    ranked = sorted(
        (
            {
                "genre_id": gid,
                "display_name": lexicon[gid]["display_name"],
                "recommended_profile": lexicon[gid]["recommended_profile"],
                "probability": round(float(probs[i]), 4),
                "raw_score": round(float(raw_scores[gid]), 4),
                "matched_keywords": matched_map[gid][:12],
            }
            for i, gid in enumerate(CANONICAL_GENRES)
        ),
        key=lambda item: (item["probability"], item["raw_score"]),
        reverse=True,
    )

    top1 = ranked[0]
    top2 = ranked[1]
    top3 = ranked[:3]

    doc_rel = float(np.mean([d.reliability for d in docs])) if docs else SOURCE_RELIABILITY["plain_text"]
    reasons: list[str] = []
    if loaded_external:
        reasons.append("Đã nạp bổ sung từ khóa từ mandatory_rules.toml.")
    else:
        reasons.append("Sử dụng bộ từ khóa chuẩn 13 thể loại nội bộ (fallback).")

    if top1["raw_score"] <= 0.0:
        confidence = 0.20
        reasons.append("Không khớp từ khóa đặc trưng nào trong 13 thể loại chuẩn.")
        chosen_genre = "unknown"
    else:
        chosen_genre = top1["genre_id"]
        prob_signal = min(max(float(top1["probability"]), 0.15), 0.96)
        margin = float(top1["raw_score"]) - float(top2["raw_score"])
        # Biên cách biệt giữa top-1 và top-2 quyết định tính dứt khoát khi đề lai 2 thể loại
        margin_signal = 1.0 / (1.0 + math.exp(-0.45 * (margin - 2.0)))
        coverage_signal = min(0.92, 0.55 + 0.09 * len(top1["matched_keywords"]))

        confidence = combine_evidence_scores(
            [
                (doc_rel, 0.5),
                (prob_signal, 1.0),
                (margin_signal, 0.85),
                (coverage_signal, 0.55),
            ]
        )
        # Nếu hai thể loại đứng đầu sát nhau, không cho vượt ngưỡng tự động chấp nhận
        if float(top1["probability"]) - float(top2["probability"]) < 0.15:
            confidence = min(confidence, gate.auto_threshold - 0.08)
            reasons.append(
                f"Đề bài có dấu hiệu lai giữa '{top1['genre_id']}' ({top1['probability']:.2%}) "
                f"và '{top2['genre_id']}' ({top2['probability']:.2%})."
            )
        reasons.append(
            f"Top-1 '{top1['genre_id']}' (softmax={top1['probability']:.2%}, "
            f"khớp {len(top1['matched_keywords'])} từ khóa: {', '.join(top1['matched_keywords'][:5])})."
        )

    return ExtractedField(
        name="detected_genre",
        value=chosen_genre,
        confidence=round(confidence, 4),
        tier=gate.classify(confidence),
        provenance=[{"source": d.source, "reliability": round(d.reliability, 4)} for d in docs],
        reasons=reasons,
        top_candidates=top3,
    )


# ---------------------------------------------------------------------------
# 7. Trích xuất thông số định dạng & phát hiện mâu thuẫn chéo
# ---------------------------------------------------------------------------


def _parse_float_vn(raw: str) -> float:
    return float(raw.strip().replace(",", "."))


def _to_cm(val: float, unit: str) -> float:
    u = unit.lower().strip()
    if u == "mm":
        return round(val / 10.0, 2)
    if u in ("in", "inch", "inches", '"'):
        return round(val * 2.54, 2)
    return round(val, 2)


def _extract_text_formatting_candidates(doc: _ParsedDocument) -> dict[str, list[dict[str, Any]]]:
    """Trích các ứng viên thông số định dạng từ văn bản đề bài / hướng dẫn."""
    text = doc.text
    found: dict[str, list[dict[str, Any]]] = {
        "paper_size": [],
        "margins": [],
        "font_family": [],
        "font_size_pt": [],
        "line_spacing": [],
        "citation_style": [],
        "page_limit": [],
        "filename_rule": [],
    }
    rel = doc.reliability

    # 1. Khổ giấy
    for m in re.finditer(
        r"(?:khổ\s*(?:giấy)?|paper\s*size|page\s*size|size)\s*[:=]?\s*\b(A4|A3|A5|Letter)\b"
        r"|\b(A4|Letter)\s*(?:paper|size)\b",
        text,
        re.IGNORECASE,
    ):
        val = (m.group(1) or m.group(2) or "").upper()
        if val == "LETTER":
            val = "Letter"
        found["paper_size"].append(
            {
                "value": val,
                "reliability": rel,
                "specificity": 0.88,
                "provenance": {"source": doc.source, "snippet": m.group(0).strip()},
            }
        )

    # 2. Lề trang (tiếng Việt & tiếng Anh)
    margin_dict: dict[str, float] = {}
    margin_patterns = [
        ("top_cm", r"(?:lề\s*trên|top\s*margin|top)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*(cm|mm|inch|inches|in)\b"),
        ("bottom_cm", r"(?:lề\s*dưới|bottom\s*margin|bottom)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*(cm|mm|inch|inches|in)\b"),
        ("left_cm", r"(?:lề\s*trái|left\s*margin|left)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*(cm|mm|inch|inches|in)\b"),
        ("right_cm", r"(?:lề\s*phải|right\s*margin|right)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*(cm|mm|inch|inches|in)\b"),
    ]
    margin_snippets: list[str] = []
    for key, pat in margin_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            margin_dict[key] = _to_cm(_parse_float_vn(m.group(1)), m.group(2))
            margin_snippets.append(m.group(0).strip())

    if not margin_dict:
        m_all = re.search(
            r"(?:căn\s*lề|lề\s*trang|all\s*margins|margins?)\s*[:=]?\s*(\d+(?:[.,]\d+)?)\s*(cm|mm|inch|inches|in)\b",
            text,
            re.IGNORECASE,
        )
        if m_all:
            cm_val = _to_cm(_parse_float_vn(m_all.group(1)), m_all.group(2))
            margin_dict = {
                "top_cm": cm_val,
                "bottom_cm": cm_val,
                "left_cm": cm_val,
                "right_cm": cm_val,
            }
            margin_snippets.append(m_all.group(0).strip())

    if margin_dict:
        found["margins"].append(
            {
                "value": margin_dict,
                "reliability": rel,
                "specificity": 0.90 if len(margin_dict) == 4 else 0.78,
                "provenance": {"source": doc.source, "snippet": "; ".join(margin_snippets)},
            }
        )

    # 3. Font chữ
    font_re = re.compile(
        r"(?:font(?:\s*chữ)?|phông\s*chữ|kiểu\s*chữ)?\s*[:=]?\s*\b"
        r"(Times\s+New\s+Roman|Arial|Calibri|Cambria|Georgia|Palatino|Verdana|Tahoma|Computer\s+Modern)\b",
        re.IGNORECASE,
    )
    canonical_fonts = {
        "times new roman": "Times New Roman",
        "arial": "Arial",
        "calibri": "Calibri",
        "cambria": "Cambria",
        "georgia": "Georgia",
        "palatino": "Palatino",
        "verdana": "Verdana",
        "tahoma": "Tahoma",
        "computer modern": "Computer Modern",
    }
    seen_fonts: set[str] = set()
    for m in font_re.finditer(text):
        raw_name = re.sub(r"\s+", " ", m.group(1).strip()).lower()
        norm_name = canonical_fonts.get(raw_name, m.group(1).strip())
        if norm_name not in seen_fonts:
            seen_fonts.add(norm_name)
            found["font_family"].append(
                {
                    "value": norm_name,
                    "reliability": rel,
                    "specificity": 0.90,
                    "provenance": {"source": doc.source, "snippet": m.group(0).strip()},
                }
            )

    # 4. Cỡ chữ (pt)
    for m in re.finditer(
        r"(?:cỡ\s*chữ|kích\s*thước\s*chữ|font\s*size|size)\s*[:=]?\s*(\d{1,2}(?:[.,]\d+)?)\s*(?:pt|point)?\b"
        r"|(?:Times\s+New\s+Roman|Arial|Calibri|Cambria)\s*[,;-]?\s*(\d{1,2}(?:[.,]\d+)?)\s*pt\b",
        text,
        re.IGNORECASE,
    ):
        val = _parse_float_vn(m.group(1) or m.group(2))
        if 8.0 <= val <= 20.0:
            found["font_size_pt"].append(
                {
                    "value": round(val, 1),
                    "reliability": rel,
                    "specificity": 0.88,
                    "provenance": {"source": doc.source, "snippet": m.group(0).strip()},
                }
            )

    # 5. Giãn dòng
    for m in re.finditer(
        r"(?:giãn\s*dòng|dãn\s*dòng|line\s*spacing)\s*[:=]?\s*(1[.,]\d+|2[.,]0|2|single|double)\b",
        text,
        re.IGNORECASE,
    ):
        raw_ls = m.group(1).lower()
        ls_val = 1.0 if raw_ls == "single" else (2.0 if raw_ls == "double" else _parse_float_vn(raw_ls))
        if 1.0 <= ls_val <= 2.5:
            found["line_spacing"].append(
                {
                    "value": round(ls_val, 2),
                    "reliability": rel,
                    "specificity": 0.88,
                    "provenance": {"source": doc.source, "snippet": m.group(0).strip()},
                }
            )

    # 6. Chuẩn trích dẫn (APA 7 / IEEE / Harvard / ...)
    citation_patterns = [
        ("apa7", r"\bAPA\s*(?:7(?:th)?|phiên\s*bản\s*7)\b"),
        ("apa7", r"(?:trích\s*dẫn|chuẩn|format|style|citation)\s*(?:theo\s*)?\bAPA\b"),
        ("ieee", r"(?:trích\s*dẫn|chuẩn|format|style|citation)\s*(?:theo\s*)?\bIEEE\b|\bIEEE\s*(?:style|format|citation)\b"),
        ("harvard", r"\bHarvard\s*(?:style|referencing|citation)?\b"),
        ("vancouver", r"\bVancouver\s*(?:style|referencing|citation)?\b"),
        ("chicago", r"\bChicago\s*(?:style|manual|citation)\b"),
    ]
    seen_cites: set[str] = set()
    for style_id, pat in citation_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m and style_id not in seen_cites:
            seen_cites.add(style_id)
            found["citation_style"].append(
                {
                    "value": style_id,
                    "reliability": rel,
                    "specificity": 0.90,
                    "provenance": {"source": doc.source, "snippet": m.group(0).strip()},
                }
            )

    # 7. Giới hạn trang / số từ
    limit_val: dict[str, int] = {}
    limit_snips: list[str] = []
    m_range = re.search(
        r"(?:từ\s*)?(\d{1,3})\s*(?:đến|tới|-|–|to)\s*(\d{1,3})\s*(?:trang|pages?)\b",
        text,
        re.IGNORECASE,
    )
    if m_range:
        limit_val["min_pages"] = int(m_range.group(1))
        limit_val["max_pages"] = int(m_range.group(2))
        limit_snips.append(m_range.group(0).strip())
    else:
        m_min = re.search(
            r"(?:tối\s*thiểu|ít\s*nhất|at\s*least|minimum|min)\s*[:=]?\s*(\d{1,3})\s*(?:trang|pages?)\b",
            text,
            re.IGNORECASE,
        )
        m_max = re.search(
            r"(?:tối\s*đa|không\s*(?:vượt\s*)?quá|at\s*most|maximum|max|up\s*to)\s*[:=]?\s*(\d{1,3})\s*(?:trang|pages?)\b",
            text,
            re.IGNORECASE,
        )
        if m_min:
            limit_val["min_pages"] = int(m_min.group(1))
            limit_snips.append(m_min.group(0).strip())
        if m_max:
            limit_val["max_pages"] = int(m_max.group(1))
            limit_snips.append(m_max.group(0).strip())

    m_w_range = re.search(
        r"(?:từ\s*)?(\d{3,5})\s*(?:đến|tới|-|–|to)\s*(\d{3,5})\s*(?:từ|words?)\b",
        text,
        re.IGNORECASE,
    )
    if m_w_range:
        limit_val["min_words"] = int(m_w_range.group(1))
        limit_val["max_words"] = int(m_w_range.group(2))
        limit_snips.append(m_w_range.group(0).strip())

    if limit_val:
        found["page_limit"].append(
            {
                "value": limit_val,
                "reliability": rel,
                "specificity": 0.87,
                "provenance": {"source": doc.source, "snippet": "; ".join(limit_snips)},
            }
        )

    # 8. Quy tắc đặt tên tệp (hỗ trợ nhiều mẫu song song như nhóm 1 SV và nhóm 2 SV)
    fname_patterns: list[str] = []
    fname_snippets: list[str] = []

    def _add_fname(candidate_name: str, snippet: str) -> None:
        cleaned = candidate_name.strip(" .,:;\"'()")
        if cleaned and cleaned not in fname_patterns:
            fname_patterns.append(cleaned)
            fname_snippets.append(snippet.strip())

    # Khớp trực tiếp trên cụm từ quy định tên tệp (kể cả số nhiều "Filenames" và "file named")
    fname_inline_re = re.compile(
        r"(?:đặt\s*tên\s*(?:file|tệp)|tên\s*(?:file|tệp)\s*(?:nộp)?|file\s*names?|naming\s*(?:rule|convention)|(?:report|submission)\s+file\s+named|file\s+named)"
        r"[^\n]{0,75}?\b([A-Za-z0-9_\[\]<>-]+\.(?:pdf|docx|zip))\b",
        re.IGNORECASE,
    )
    for m in fname_inline_re.finditer(text):
        _add_fname(m.group(1), m.group(0))

    # Khớp khối hướng dẫn đặt tên kéo dài nhiều dòng (ví dụ ví dụ 1 SV và 2 SV ở các gạch đầu dòng tiếp theo)
    fname_block_re = re.compile(
        r"(?:đặt\s*tên\s*(?:file|tệp)|tên\s*(?:file|tệp)\s*(?:nộp)?|file\s*names?|naming\s*(?:rule|convention))",
        re.IGNORECASE,
    )
    file_token_re = re.compile(r"\b([A-Za-z0-9_\[\]<>-]+\.(?:pdf|docx|zip))\b", re.IGNORECASE)
    for bm in fname_block_re.finditer(text):
        window = text[bm.start() : bm.start() + 420]
        for fm in file_token_re.finditer(window):
            _add_fname(fm.group(1), fm.group(0))

    if not fname_patterns:
        for m_pattern in re.finditer(
            r"\b((?:MSSV|SV\d+|StudentID|Nhom\w*|Group\w*)[A-Za-z0-9_\[\]-]*\.(?:pdf|docx|zip))\b",
            text,
            re.IGNORECASE,
        ):
            _add_fname(m_pattern.group(1), m_pattern.group(0))

    if fname_patterns:
        combined_rule = " | ".join(fname_patterns)
        found["filename_rule"].append(
            {
                "value": combined_rule,
                "reliability": rel,
                "specificity": 0.90 if len(fname_snippets) > 0 else 0.80,
                "provenance": {
                    "source": doc.source,
                    "snippet": "; ".join(fname_snippets[:6]),
                },
            }
        )

    return found


def _canonical_spec_key(val: Any) -> str:
    return json.dumps(val, sort_keys=True, ensure_ascii=False)


def _extract_formatting_specs(
    docs: list[_ParsedDocument], gate: InformationGate
) -> dict[str, ExtractedField]:
    """Tổng hợp thông số định dạng từ XML (.docx) và văn bản; tự thưởng khớp chéo & phạt mâu thuẫn."""
    spec_names = (
        "paper_size",
        "margins",
        "font_family",
        "font_size_pt",
        "line_spacing",
        "citation_style",
        "page_limit",
        "filename_rule",
    )
    grouped: dict[str, list[dict[str, Any]]] = {k: [] for k in spec_names}

    for doc in docs:
        for key, xml_entry in doc.xml_specs.items():
            if key in grouped:
                grouped[key].append(
                    {
                        "value": xml_entry["value"],
                        "reliability": xml_entry["reliability"],
                        "specificity": 0.92,
                        "provenance": xml_entry["provenance"],
                    }
                )
        text_cands = _extract_text_formatting_candidates(doc)
        for key, items in text_cands.items():
            grouped[key].extend(items)

    results: dict[str, ExtractedField] = {}
    for key in spec_names:
        cands = grouped[key]
        if not cands:
            results[key] = ExtractedField(
                name=key,
                value=None,
                confidence=0.0,
                tier=TIER_REJECT_OR_HOLD,
                provenance=[],
                reasons=[
                    f"Không thấy quy định tường minh về '{key}' trong đầu vào; cần đối chiếu thông báo giảng viên hoặc áp dụng hồ sơ mặc định."
                ],
            )
            continue

        # Riêng filename_rule: gộp các mẫu đặt tên bổ trợ (ví dụ nhóm 1 SV & nhóm 2 SV) thay vì coi là mâu thuẫn
        if key == "filename_rule" and len(cands) > 1:
            merged_patterns: list[str] = []
            for c in cands:
                for part in str(c["value"]).split("|"):
                    p_clean = part.strip()
                    if p_clean and p_clean not in merged_patterns:
                        merged_patterns.append(p_clean)
            if merged_patterns:
                merged_val = " | ".join(merged_patterns)
                cands = [
                    {
                        **c,
                        "value": merged_val,
                    }
                    for c in cands
                ]

        # Nhóm các giá trị tương đương để phát hiện đồng thuận hoặc mâu thuẫn
        buckets: dict[str, list[dict[str, Any]]] = {}
        for c in cands:
            ck = _canonical_spec_key(c["value"])
            buckets.setdefault(ck, []).append(c)

        ranked_buckets = sorted(
            buckets.values(),
            key=lambda b: (len({x["provenance"]["source"] for x in b}), max(x["reliability"] for x in b), len(b)),
            reverse=True,
        )
        winner_bucket = ranked_buckets[0]
        winner_value = winner_bucket[0]["value"]
        distinct_sources = {x["provenance"]["source"] for x in winner_bucket}

        signals: list[tuple[float, float]] = [
            (max(x["reliability"] for x in winner_bucket), 0.75),
            (max(x["specificity"] for x in winner_bucket), 0.55),
        ]
        reasons: list[str] = []

        if len(distinct_sources) >= 2:
            # Thưởng đối chiếu chéo khi >= 2 tệp thống nhất cùng giá trị
            signals.append((0.82, 0.7))
            reasons.append(f"Đối chiếu chéo khớp giữa {len(distinct_sources)} nguồn đầu vào.")
        else:
            reasons.append(f"Trích xuất từ nguồn '{next(iter(distinct_sources))}'.")

        has_conflict = len(ranked_buckets) > 1
        if has_conflict:
            alt_values = [b[0]["value"] for b in ranked_buckets[1:]]
            # Phạt mâu thuẫn để hạ xuống NEEDS_CONFIRMATION bắt buộc người dùng quyết định
            signals.append((0.12, 1.45))
            reasons.append(
                f"Phát hiện mâu thuẫn quy định '{key}': giá trị chính={winner_value!r}, "
                f"giá trị khác={alt_values!r}."
            )

        confidence = combine_evidence_scores(signals)
        if has_conflict:
            confidence = min(max(confidence, gate.confirm_threshold + 0.03), gate.auto_threshold - 0.12)

        results[key] = ExtractedField(
            name=key,
            value=winner_value,
            confidence=round(confidence, 4),
            tier=gate.classify(confidence),
            provenance=[x["provenance"] for x in cands],
            reasons=reasons,
        )

    return results


# ---------------------------------------------------------------------------
# 8. Trích xuất và kiểm tổng điểm Rubric (Checksum Audit)
# ---------------------------------------------------------------------------


_TOTAL_LINE_RE = re.compile(
    r"(?<!\w)(?:tổng(?:\s+(?:cộng|điểm|số(?:\s+điểm)?))?|thang\s+điểm|total(?:\s+(?:score|points?|marks?))?|grand\s+total|max(?:imum)?\s+score)"
    r"\s*[:=\-]?\s*(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts|marks?)?",
    re.IGNORECASE,
)

# Khớp tổng điểm công bố gắn phạm vi chương/đề/rubric (ví dụ: "Chapter 1: Solutions (9.0 points)")
_SCOPE_TOTAL_RE = re.compile(
    r"(?<!\w)(?:chapter\s+\d+|chương\s+\d+|final\s+report|this\s+rubric|solutions|full\s+report)"
    r"[^\n()]{0,45}\(\s*(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts|marks?)\.?\s*\)",
    re.IGNORECASE,
)

# Nhận diện tiêu đề câu/bài bị ngắt 2 dòng trong PDF booktabs (ví dụ: "Exercise 1\n(0.5 points)")
_WRAPPED_ITEM_HEAD_RE = re.compile(
    r"^\s*(?:#+\s*)?(?:\*{1,2})?((?:exercise|question|problem|task|bài|câu)\s+\d+[a-z]?)(?:\*{1,2})?\s*[:.\-–]?\s*$",
    re.IGNORECASE,
)
_WRAPPED_SCORE_LINE_RE = re.compile(
    r"^\s*[\(\[]\s*(\d+(?:[.,]\d+)?)\s*(?:/\s*\d+(?:[.,]\d+)?)?\s*(%|điểm|đ|points?|pts|marks?)\.?\s*[\)\]]\s*$",
    re.IGNORECASE,
)

# Khớp dòng tiêu chí/bài/câu kèm điểm số trong văn bản thuần (tránh nhầm '13 pt' của font chữ)
_PROSE_ITEM_PATTERNS: tuple[re.Pattern[str], ...] = (
    # Dạng tiêu đề câu/bài tiếng Việt & tiếng Anh kèm điểm trong ngoặc tròn hoặc ngoặc vuông:
    # "Exercise 1 (0.5 points)", "Câu 1 (3 điểm)", "Câu 2 (7,0 điểm)", "Bài 3 (1.25 đ)",
    # "Câu 1 [2.5đ]", "Question 1 (4 points)", "Problem 2 [6 pts]", "Câu 1: Nội dung (3 điểm)"
    re.compile(
        r"^\s*(?:#+\s*)?(?:[-*•]\s*)?(?:\*{1,2}|_{1,2})?"
        r"((?:exercise|bài|câu|phần|mục|tiêu\s*chí|question|problem|task|part|criterion|section)\b[^\n]{0,75}?)"
        r"(?:\*{1,2}|_{1,2})?\s*[\(\[]\s*(\d+(?:[.,]\d+)?)\s*(?:/\s*\d+(?:[.,]\d+)?)?\s*(%|điểm|đ|points?|pts|marks?)\.?\s*[\)\]]",
        re.IGNORECASE,
    ),
    # Dạng: "- Phân tích hồi quy: 3.0 điểm", "1. Cơ sở lý thuyết - 2,5 điểm"
    re.compile(
        r"^\s*(?:[-*•]|\d+[.)])\s*([^\n:–-]{3,80}?)\s*[:–-]\s*(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts|marks?)\.?(?!\w)",
        re.IGNORECASE,
    ),
    # Dạng: "Tiêu chí 1 - Trình bày: 1.5 điểm", "Phần 1 - Đặc tả yêu cầu SRS: 2.5 điểm"
    re.compile(
        r"^\s*(?:#+\s*)?(?:\*{1,2}|_{1,2})?"
        r"((?:exercise|bài|câu|phần|mục|tiêu\s*chí|question|problem|task|part|criterion)\s+[^\n:]{1,75}?)"
        r"(?:\*{1,2}|_{1,2})?\s*[:\-]\s*(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts|marks?)\.?(?!\w)",
        re.IGNORECASE,
    ),
)

_SCORE_CELL_RE = re.compile(
    r"^\s*(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts|marks?)?\s*(?:/\s*\d+(?:[.,]\d+)?)?\s*$",
    re.IGNORECASE,
)
_TOTAL_LABEL_RE = re.compile(
    r"^\s*(?:tổng(?:\s+(?:cộng|điểm|số(?:\s+điểm)?))?|thang\s+điểm|total(?:\s+(?:score|points?|marks?))?|grand\s+total|sum)\s*[:\-–]?\s*$",
    re.IGNORECASE,
)


def _normalize_unit(raw_unit: str | None) -> str:
    if not raw_unit:
        return "points"
    u = raw_unit.strip().lower()
    if u == "%":
        return "%"
    return "points"


def _extract_rubric_from_tables(doc: _ParsedDocument) -> tuple[list[dict[str, Any]], float | None, str]:
    """Trích các mục điểm và tổng điểm công bố từ bảng cấu trúc (DOCX / PDF / Markdown)."""
    items: list[dict[str, Any]] = []
    declared_total: float | None = None
    unit_detected = "points"

    score_header_re = re.compile(
        r"(?:điểm|thang\s*điểm|trọng\s*số|score|points?|pts|marks?|weight|%)",
        re.IGNORECASE,
    )
    label_header_re = re.compile(
        r"(?:tiêu\s*chí|nội\s*dung|câu|bài|phần|mục|criterion|criteria|item|section|question|task|component)",
        re.IGNORECASE,
    )

    for tbl in doc.tables:
        rows = tbl["rows"]
        if len(rows) < 2:
            continue
        header = rows[0]
        score_cols = [i for i, h in enumerate(header) if score_header_re.search(h)]
        if not score_cols:
            continue
        score_col = score_cols[-1]
        label_cols = [i for i, h in enumerate(header) if i != score_col and label_header_re.search(h)]
        label_col = label_cols[0] if label_cols else (0 if score_col != 0 else min(1, len(header) - 1))

        header_unit = "%" if "%" in header[score_col] else "points"

        for row in rows[1:]:
            if score_col >= len(row):
                continue
            raw_score = row[score_col].strip()
            m_sc = _SCORE_CELL_RE.match(raw_score)
            if not m_sc:
                continue
            pts = _parse_float_vn(m_sc.group(1))
            unit = _normalize_unit(m_sc.group(2)) if m_sc.group(2) else header_unit
            label = row[label_col].strip() if label_col < len(row) else ""
            if not label:
                # Nếu cột label trống (ví dụ hàng Tổng ghép ô), thử tìm ở các ô khác
                label = " ".join(c for i, c in enumerate(row) if i != score_col and c.strip()).strip()
            if not label:
                continue

            if _TOTAL_LABEL_RE.match(label):
                declared_total = pts
                unit_detected = unit
            else:
                items.append(
                    {
                        "label": label,
                        "points": round(pts, 4),
                        "unit": unit,
                        "source": tbl["source"],
                        "page": tbl.get("page"),
                        "reliability": tbl["reliability"],
                        "cross_verified": False,
                    }
                )
                unit_detected = unit

    return items, declared_total, unit_detected


def _extract_horizontal_summary_total(lines: list[str]) -> float | None:
    """Bắt tổng điểm từ bảng tóm tắt ngang không viền kiểu LaTeX booktabs (Exercise .. Total / Points .. 9.0)."""
    for idx, line in enumerate(lines):
        if line.strip().lower() not in ("exercise", "question", "problem", "bài", "câu"):
            continue
        # Tìm nhãn Total và dòng Points trong cửa sổ 25 dòng kế tiếp
        window = [ln.strip() for ln in lines[idx : idx + 35] if ln.strip()]
        try:
            total_pos = next(i for i, w in enumerate(window) if w.lower() in ("total", "tổng", "tổng cộng"))
            points_pos = next(
                i for i in range(total_pos + 1, min(len(window), total_pos + 4))
                if window[i].lower() in ("points", "point", "score", "điểm")
            )
        except StopIteration:
            continue
        num_cols = total_pos  # số lượng cột bài + cột Total (vì idx 0 là 'Exercise')
        val_tokens = window[points_pos + 1 : points_pos + 1 + num_cols]
        if len(val_tokens) == num_cols and _SCORE_CELL_RE.match(val_tokens[-1]):
            return _parse_float_vn(_SCORE_CELL_RE.match(val_tokens[-1]).group(1))  # type: ignore[union-attr]
    return None


def _extract_borderless_criteria_fallback(doc: _ParsedDocument) -> list[dict[str, Any]]:
    """Fallback trích các dòng tiêu chí con kết thúc bằng trọng số điểm khi không có bảng kẻ ô và không có tiêu đề bài cha.

    Vì sao chỉ gọi khi cả bảng có viền lẫn tiêu đề Exercise/Câu đều rỗng:
    - Bảo đảm tuyệt đối không bao giờ cộng đúp tổng điểm bài cha (ví dụ 9.0) với các tiêu chí con (cũng 9.0).
    """
    lines = [ln.strip() for ln in doc.text.splitlines() if ln.strip()]
    items: list[dict[str, Any]] = []
    in_criteria_block = False
    pending_label: list[str] = []

    header_markers = {"criterion", "criteria", "tiêu chí", "requirement", "yêu cầu"}
    weight_line_re = re.compile(r"^(\d+(?:[.,]\d+)?)\s*(%|điểm|đ|points?|pts)?$", re.IGNORECASE)
    stop_line_re = re.compile(r"^(?:note\.|page\s+\d+|chú\s+ý|ghi\s+chú)", re.IGNORECASE)

    for ln in lines:
        low = ln.lower()
        if low in header_markers:
            in_criteria_block = True
            pending_label = []
            continue
        if low in ("points", "điểm", "score", "trọng số") and in_criteria_block:
            pending_label = []
            continue
        if stop_line_re.match(ln):
            in_criteria_block = False
            pending_label = []
            continue
        if not in_criteria_block:
            continue

        m_w = weight_line_re.match(ln)
        if m_w:
            pts = _parse_float_vn(m_w.group(1))
            if 0.0 < pts <= 100.0 and pending_label:
                label = pending_label[0][:80]
                if not _TOTAL_LABEL_RE.match(label):
                    items.append(
                        {
                            "label": label,
                            "points": round(pts, 4),
                            "unit": _normalize_unit(m_w.group(2)),
                            "source": doc.source,
                            "page": None,
                            "reliability": doc.reliability,
                            "cross_verified": False,
                        }
                    )
                pending_label = []
        else:
            pending_label.append(ln)

    return items


def _extract_rubric_from_prose(doc: _ParsedDocument) -> tuple[list[dict[str, Any]], float | None, str]:
    """Trích mốc điểm từng bài/tiêu chí và tổng điểm công bố từ văn bản (gồm cả tiêu đề ngắt 2 dòng)."""
    items: list[dict[str, Any]] = []
    seen_item_keys: set[str] = set()
    declared_total: float | None = None
    scope_total: float | None = None
    unit_detected = "points"

    raw_lines = [ln.strip() for ln in doc.text.splitlines()]
    # Ghép trước cặp dòng ngắt tiêu đề kiểu LaTeX booktabs: "Exercise 1" + "(0.5 points)"
    merged_lines: list[str] = []
    idx = 0
    while idx < len(raw_lines):
        cur = raw_lines[idx]
        if not cur:
            idx += 1
            continue
        if _WRAPPED_ITEM_HEAD_RE.match(cur):
            nxt_idx = idx + 1
            while nxt_idx < len(raw_lines) and not raw_lines[nxt_idx]:
                nxt_idx += 1
            if nxt_idx < len(raw_lines) and _WRAPPED_SCORE_LINE_RE.match(raw_lines[nxt_idx]):
                merged_lines.append(f"{cur} {raw_lines[nxt_idx]}")
                idx = nxt_idx + 1
                continue
        merged_lines.append(cur)
        idx += 1

    # Kiểm tra bảng tóm tắt ngang booktabs (Exercise 1..10 Total / Points ... 9.0)
    horiz_total = _extract_horizontal_summary_total(merged_lines)
    if horiz_total is not None:
        declared_total = horiz_total

    for line in merged_lines:
        if not line or line.startswith("|"):
            continue

        # Bắt tổng điểm công bố theo phạm vi chương/báo cáo (ví dụ: "Chapter 1: Solutions (9.0 points)")
        m_scope = _SCOPE_TOTAL_RE.search(line)
        if m_scope and scope_total is None:
            scope_total = _parse_float_vn(m_scope.group(1))
            if m_scope.group(2):
                unit_detected = _normalize_unit(m_scope.group(2))

        # Bắt và tách cụm tổng điểm công bố trực tiếp (kể cả khi nằm trong ngoặc ở dòng tiêu đề)
        working_line = line
        m_tot = _TOTAL_LINE_RE.search(working_line)
        if m_tot:
            declared_total = _parse_float_vn(m_tot.group(1))
            if m_tot.group(2):
                unit_detected = _normalize_unit(m_tot.group(2))
            working_line = (
                working_line[: m_tot.start()] + " " + working_line[m_tot.end() :]
            ).strip(" ()[]-–:")
            if not working_line:
                continue

        for pat in _PROSE_ITEM_PATTERNS:
            m_it = pat.match(working_line)
            if m_it:
                label = m_it.group(1).strip(" :-–•*")
                pts = _parse_float_vn(m_it.group(2))
                unit = _normalize_unit(m_it.group(3))
                norm_key = re.sub(r"\s+", " ", label.lower())
                if (
                    label
                    and norm_key not in seen_item_keys
                    and not _TOTAL_LABEL_RE.match(label)
                    and not _TOTAL_LINE_RE.search(label)
                    and 0.0 < pts <= 100.0
                ):
                    seen_item_keys.add(norm_key)
                    items.append(
                        {
                            "label": label,
                            "points": round(pts, 4),
                            "unit": unit,
                            "source": doc.source,
                            "page": None,
                            "reliability": doc.reliability,
                            "cross_verified": False,
                        }
                    )
                    unit_detected = unit
                    break

    final_total = declared_total if declared_total is not None else scope_total
    return items, final_total, unit_detected


def _extract_rubric_single_doc(doc: _ParsedDocument) -> tuple[list[dict[str, Any]], float | None, str]:
    """Ưu tiên phân cấp: (1) bảng cấu trúc có viền -> (2) tiêu đề bài/câu -> (3) dòng tiêu chí không viền."""
    tbl_items, tbl_total, tbl_unit = _extract_rubric_from_tables(doc)
    prose_items, prose_total, prose_unit = _extract_rubric_from_prose(doc)

    if tbl_items:
        total = tbl_total if tbl_total is not None else prose_total
        unit = tbl_unit or prose_unit
        return tbl_items, total, unit
    if prose_items:
        return prose_items, prose_total, prose_unit

    # Fallback cuối cho rubric booktabs phẳng chỉ gồm dòng tiêu chí (không bao giờ cộng đúp với bài cha)
    flat_items = _extract_borderless_criteria_fallback(doc)
    if flat_items:
        return flat_items, prose_total, flat_items[0]["unit"]
    return [], prose_total, prose_unit


def _audit_rubric(
    prompt_docs: list[_ParsedDocument],
    rubric_doc: _ParsedDocument | None,
    gate: InformationGate,
) -> dict[str, Any]:
    """Đối chiếu mốc điểm rubric, kiểm tra checksum tổng điểm và đối chiếu chéo đề <-> rubric."""
    prompt_items: list[dict[str, Any]] = []
    prompt_total: float | None = None
    prompt_unit = "points"

    for pdoc in prompt_docs:
        its, tot, u = _extract_rubric_single_doc(pdoc)
        if its:
            prompt_items.extend(its)
            prompt_unit = u
        if tot is not None and prompt_total is None:
            prompt_total = tot

    rubric_items: list[dict[str, Any]] = []
    rubric_total: float | None = None
    rubric_unit = "points"
    if rubric_doc is not None:
        rubric_items, rubric_total, rubric_unit = _extract_rubric_single_doc(rubric_doc)

    # Chọn nguồn rubric chính (ưu tiên tệp --rubric nếu có mục điểm; đối chiếu chéo với đề bài)
    reasons: list[str] = []
    cross_verified_match = False
    cross_conflict = False

    if rubric_items:
        active_items = rubric_items
        declared_total = rubric_total if rubric_total is not None else prompt_total
        unit = rubric_unit
        if prompt_items:
            p_sum = round(sum(it["points"] for it in prompt_items), 4)
            r_sum = round(sum(it["points"] for it in rubric_items), 4)
            if abs(p_sum - r_sum) <= 1e-3 and len(prompt_items) == len(rubric_items):
                cross_verified_match = True
                for it in active_items:
                    it["cross_verified"] = True
                reasons.append(
                    f"Đối chiếu chéo đề bài và rubric khớp hoàn toàn ({len(active_items)} mục, tổng {r_sum:g})."
                )
            elif abs(p_sum - r_sum) > 1e-3:
                cross_conflict = True
                reasons.append(
                    f"Phát hiện chênh lệch giữa đề bài (tổng {p_sum:g}) và tệp rubric (tổng {r_sum:g})."
                )
        elif prompt_total is not None and rubric_total is not None and abs(prompt_total - rubric_total) <= 1e-3:
            cross_verified_match = True
            reasons.append(
                f"Đối chiếu chéo tổng điểm công bố giữa đề bài và rubric khớp hoàn toàn ({rubric_total:g})."
            )
    else:
        active_items = prompt_items
        declared_total = prompt_total if prompt_total is not None else rubric_total
        unit = prompt_unit

    # Giữ đồng nhất đơn vị điểm chính (tránh cộng lẫn % với thang điểm 10)
    if active_items:
        primary_items = [it for it in active_items if it["unit"] == unit]
        if primary_items:
            active_items = primary_items

    if not active_items:
        return {
            "status": "NOT_FOUND",
            "consistent": False,
            "unit": unit,
            "items": [],
            "computed_total": 0.0,
            "computed_sum": 0.0,
            "declared_total": declared_total,
            "inferred_standard_total": None,
            "delta": None,
            "discrepancy": None,
            "checksum_match": None,
            "confidence": 0.0,
            "tier": TIER_REJECT_OR_HOLD,
            "reasons": ["Không trích xuất được bảng phân bổ điểm rubric từ tài liệu đầu vào."],
            "provenance": [],
        }

    computed_total = round(sum(float(it["points"]) for it in active_items), 4)
    avg_rel = float(np.mean([float(it["reliability"]) for it in active_items]))
    signals: list[tuple[float, float]] = [(avg_rel, 0.85)]

    if cross_verified_match:
        signals.append((0.86, 0.8))
    if cross_conflict:
        signals.append((0.15, 1.3))

    delta: float | None = None
    checksum_match: bool | None = None
    inferred_standard_total: float | None = None

    if declared_total is not None:
        delta = round(computed_total - float(declared_total), 4)
        checksum_match = abs(delta) <= 1e-3
        if checksum_match:
            status = "MATCH"
            # Checksum khớp là bằng chứng cực mạnh tăng độ tin cậy lên vùng AUTO_ACCEPT
            signals.append((0.94, 1.3))
            reasons.append(
                f"Kiểm tổng điểm rubric KHỚP: sum(items) = {computed_total:g} == declared_total = {declared_total:g}."
            )
        else:
            status = "MISMATCH"
            # Checksum lệch là tín hiệu mâu thuẫn nghiêm trọng -> bắt buộc hạ xuống NEEDS_CONFIRMATION
            signals.append((0.10, 1.6))
            reasons.append(
                f"Lệch tổng điểm rubric: tổng các mục = {computed_total:g}, "
                f"tổng công bố = {declared_total:g} (độ lệch = {delta:+g})."
            )
    elif abs(computed_total - 10.0) <= 1e-3 or abs(computed_total - 100.0) <= 1e-3:
        # Đề thi thường ghi điểm từng câu cộng đúng bằng 10.0 hoặc 100.0 mà không có dòng "Tổng điểm" riêng
        inferred_standard_total = 10.0 if abs(computed_total - 10.0) <= 1e-3 else 100.0
        status = "STANDARD_SCALE_MATCH"
        delta = 0.0
        checksum_match = True
        signals.append((0.78, 0.75))
        reasons.append(
            f"Không có dòng tổng điểm riêng nhưng tổng các mục ({computed_total:g}) "
            f"khớp chính xác thang điểm chuẩn {inferred_standard_total:g}."
        )
    else:
        status = "NO_DECLARED_TOTAL"
        signals.append((0.45, 0.7))
        reasons.append(
            f"Trích được {len(active_items)} mục (tổng tính = {computed_total:g}) "
            f"nhưng tài liệu không ghi rõ tổng điểm công bố để đối chiếu checksum."
        )

    confidence = combine_evidence_scores(signals)

    # Bảo đảm bất biến phân tầng theo kết quả kiểm tổng điểm
    if status == "MISMATCH" or cross_conflict:
        confidence = min(max(confidence, gate.confirm_threshold + 0.04), gate.auto_threshold - 0.14)
        tier = TIER_NEEDS_CONFIRMATION
    elif status == "NO_DECLARED_TOTAL":
        confidence = min(max(confidence, gate.confirm_threshold + 0.05), gate.auto_threshold - 0.08)
        tier = TIER_NEEDS_CONFIRMATION
    else:
        tier = gate.classify(confidence)

    provenance = [
        {"source": it["source"], "page": it["page"], "reliability": it["reliability"]}
        for it in active_items
    ]

    return {
        "status": status,
        "consistent": bool(checksum_match),
        "unit": unit,
        "items": active_items,
        "computed_total": computed_total,
        "computed_sum": computed_total,
        "declared_total": declared_total,
        "inferred_standard_total": inferred_standard_total,
        "delta": delta,
        "discrepancy": delta,
        "checksum_match": checksum_match,
        "confidence": round(confidence, 4),
        "tier": tier,
        "reasons": reasons,
        "provenance": provenance,
    }


# ---------------------------------------------------------------------------
# 9. Trích xuất mệnh đề ứng viên & tạo câu hỏi xác nhận (chỉ cho NEEDS_CONFIRMATION)
# ---------------------------------------------------------------------------


def _extract_candidate_claims(docs: list[_ParsedDocument]) -> list[dict[str, Any]]:
    """Tách các mệnh đề có chứa số liệu hoặc trích dẫn từ tài liệu để đưa qua InformationGate."""
    claims: list[dict[str, Any]] = []
    seen_texts: set[str] = set()

    for doc in docs:
        for chunk in doc.chunks:
            sentences = re.split(r"(?<=[.!?])\s+|\n+", chunk.text)
            for sent in sentences:
                clean = sent.strip()
                if len(clean.split()) < 4 or clean in seen_texts:
                    continue

                has_nums = bool(_NUMBER_CLAIM_RE.search(clean))
                has_cit = bool(_CITATION_CLAIM_RE.search(clean))
                has_unverified = bool(_UNVERIFIED_MARKER_RE.search(clean))
                if not (has_nums or has_cit or has_unverified):
                    continue

                seen_texts.add(clean)
                # Xác định trạng thái nguồn xác minh:
                # Trang sơ đồ (< 0.45) hoặc câu gắn cờ chưa kiểm chứng đều bị coi là chưa xác minh
                from_diagram_page = chunk.extraction_reliability <= SOURCE_RELIABILITY["diagram_label"] + 0.05
                verified_source = (not has_unverified) and (not from_diagram_page) and (
                    chunk.extraction_reliability >= SOURCE_RELIABILITY["plain_text"]
                )

                signals: list[tuple[float, float]] = [(chunk.extraction_reliability, 1.0)]
                if has_unverified:
                    signals.append((0.18, 1.1))
                elif verified_source:
                    signals.append((0.72, 0.5))
                conf = combine_evidence_scores(signals)
                if from_diagram_page:
                    conf = min(conf, DIAGRAM_TEXT_CONFIDENCE_CAP)

                claims.append(
                    {
                        "claim_id": f"claim_{len(claims) + 1}",
                        "text": clean,
                        "source": chunk.source,
                        "page": chunk.page,
                        "has_numbers": has_nums,
                        "has_citation": has_cit,
                        "verified_source": verified_source,
                        "unverified_external": has_unverified,
                        "confidence": round(conf, 4),
                    }
                )
    return claims


def _build_confirmation_questions(report: IntakeReport) -> list[dict[str, Any]]:
    """Sinh danh sách câu hỏi xác nhận CHỈ dành cho các mục ở tầng NEEDS_CONFIRMATION."""
    questions: list[dict[str, Any]] = []

    if report.detected_language.tier == TIER_NEEDS_CONFIRMATION:
        questions.append(
            {
                "field": "detected_language",
                "current_value": report.detected_language.value,
                "confidence": report.detected_language.confidence,
                "question": (
                    f"Ngôn ngữ bài nộp dự đoán là '{report.detected_language.value}' "
                    f"(tin cậy {report.detected_language.confidence:.2f}). "
                    "Vui lòng xác nhận ngôn ngữ viết chính thức (tiếng Việt hay tiếng Anh)."
                ),
                "reasons": report.detected_language.reasons,
            }
        )

    if report.detected_genre.tier == TIER_NEEDS_CONFIRMATION:
        cand_desc = ", ".join(
            f"{c['genre_id']} ({c['probability']:.0%})"
            for c in (report.detected_genre.top_candidates or [])[:3]
        )
        questions.append(
            {
                "field": "detected_genre",
                "current_value": report.detected_genre.value,
                "confidence": report.detected_genre.confidence,
                "question": (
                    f"Thể loại tài liệu chưa dứt khoát (ứng viên hàng đầu: {cand_desc}). "
                    "Bạn muốn áp dụng chuẩn thể loại nào?"
                ),
                "reasons": report.detected_genre.reasons,
            }
        )

    for spec_name, spec_field in report.formatting_specs.items():
        if spec_field.tier == TIER_NEEDS_CONFIRMATION:
            questions.append(
                {
                    "field": f"formatting_specs.{spec_name}",
                    "current_value": spec_field.value,
                    "confidence": spec_field.confidence,
                    "question": (
                        f"Thông số định dạng '{spec_name}' đang có giá trị dự kiến {spec_field.value!r} "
                        f"(tin cậy {spec_field.confidence:.2f}). Vui lòng xác nhận quy định chính xác."
                    ),
                    "reasons": spec_field.reasons,
                }
            )

    if report.rubric_audit.get("tier") == TIER_NEEDS_CONFIRMATION:
        comp = report.rubric_audit.get("computed_total")
        decl = report.rubric_audit.get("declared_total")
        delta = report.rubric_audit.get("delta")
        if report.rubric_audit.get("status") == "MISMATCH":
            q_text = (
                f"Tổng các mục rubric tính được là {comp:g} nhưng tổng công bố là {decl:g} "
                f"(độ lệch {delta:+g}). Vui lòng xác nhận lại thang điểm từng mục."
            )
        else:
            q_text = (
                f"Rubric có tổng các mục bằng {comp:g} nhưng thiếu tổng điểm công bố hoặc có chênh lệch. "
                "Vui lòng xác nhận tổng thang điểm chính thức."
            )
        questions.append(
            {
                "field": "rubric_audit",
                "current_value": {
                    "computed_total": comp,
                    "declared_total": decl,
                    "delta": delta,
                },
                "confidence": report.rubric_audit.get("confidence", 0.0),
                "question": q_text,
                "reasons": report.rubric_audit.get("reasons", []),
            }
        )

    for claim in report.gated_claims.get("needs_confirmation", []):
        questions.append(
            {
                "field": f"claim.{claim['claim_id']}",
                "current_value": claim["text"],
                "confidence": claim["confidence"],
                "question": (
                    f"Mệnh đề chưa xác minh hoặc độ tin cậy trung bình: \"{claim['text']}\". "
                    "Vui lòng xác nhận nguồn gốc số liệu/trích dẫn trước khi đưa vào bài."
                ),
                "reasons": [claim.get("gate_reason", "Cần xác nhận.")],
            }
        )

    return questions


# ---------------------------------------------------------------------------
# 10. Hàm điều phối chính & giao diện dòng lệnh (CLI)
# ---------------------------------------------------------------------------


def build_intake_report(
    input_paths: list[str],
    rubric_path: str | None = None,
    query: str = "",
    budget_words: int = 600,
    auto_threshold: float = DEFAULT_AUTO_THRESHOLD,
    confirm_threshold: float = DEFAULT_CONFIRM_THRESHOLD,
    rules_path: str | None = None,
) -> IntakeReport:
    """Thực thi toàn bộ pipeline đánh giá tin cậy đầu vào và trả về IntakeReport."""
    if not input_paths:
        raise ValueError("Cần cung cấp ít nhất một đường dẫn tệp đầu vào.")

    gate = InformationGate(auto_threshold=auto_threshold, confirm_threshold=confirm_threshold)

    prompt_docs = [_read_document(p, role="input") for p in input_paths]
    rubric_doc = _read_document(rubric_path, role="rubric") if rubric_path else None
    all_docs = prompt_docs + ([rubric_doc] if rubric_doc is not None else [])

    inputs_meta = [
        {
            "source": d.source,
            "role": d.role,
            "format": d.extension,
            "page_count": d.page_count,
            "word_count": len(d.text.split()),
            "table_count": len(d.tables),
            "reliability": round(d.reliability, 4),
        }
        for d in all_docs
    ]

    rules_file = pathlib.Path(rules_path) if rules_path else None
    detected_language = _detect_language(all_docs, gate)
    detected_genre = _detect_genre(all_docs, gate, rules_path=rules_file)
    formatting_specs = _extract_formatting_specs(all_docs, gate)
    rubric_audit = _audit_rubric(prompt_docs, rubric_doc, gate)

    diagram_pages: list[dict[str, Any]] = []
    all_chunks: list[EvidenceChunk] = []
    for d in all_docs:
        diagram_pages.extend(d.diagram_pages)
        all_chunks.extend(d.chunks)

    raw_claims = _extract_candidate_claims(all_docs)
    gated_claims = gate.filter_claims(raw_claims)

    selected_evidence = select_salient_evidence(
        chunks=all_chunks,
        query=query,
        max_words=budget_words,
        min_confidence=confirm_threshold,
        lambda_mmr=0.7,
    )

    report = IntakeReport(
        inputs=inputs_meta,
        detected_language=detected_language,
        detected_genre=detected_genre,
        formatting_specs=formatting_specs,
        rubric_audit=rubric_audit,
        diagram_pages_requiring_vision=diagram_pages,
        gated_claims=gated_claims,
        selected_evidence=selected_evidence,
        confirmation_questions=[],
    )
    report.confirmation_questions = _build_confirmation_questions(report)
    return report


def analyze_intake(
    input_paths: list[str],
    rubric_path: str | None = None,
    query: str = "",
    budget_words: int = 600,
    auto_threshold: float = DEFAULT_AUTO_THRESHOLD,
    confirm_threshold: float = DEFAULT_CONFIRM_THRESHOLD,
) -> dict[str, Any]:
    """Phân tích đầu vào đa định dạng và trả về dict sẵn sàng xuất JSON."""
    report = build_intake_report(
        input_paths=input_paths,
        rubric_path=rubric_path,
        query=query,
        budget_words=budget_words,
        auto_threshold=auto_threshold,
        confirm_threshold=confirm_threshold,
    )
    return report.to_dict()


def _print_summary(report_dict: dict[str, Any], budget_words: int) -> None:
    """In tóm tắt gọn gàng kết quả kiểm định đầu vào ra stdout."""
    lang = report_dict["detected_language"]
    genre = report_dict["detected_genre"]
    rubric = report_dict["rubric_audit"]
    diagrams = report_dict["diagram_pages_requiring_vision"]
    claims_sum = report_dict["gated_claims"]["summary"]
    selected = report_dict["selected_evidence"]
    used_words = sum(len(c["text"].split()) for c in selected)

    print("=== INTAKE CONFIDENCE & SELECTIVE GATING REPORT ===")
    print(f"Tệp đầu vào ({len(report_dict['inputs'])}): " + ", ".join(i["source"] for i in report_dict["inputs"]))
    print(f"Ngôn ngữ: {lang['value']} | tin cậy={lang['confidence']:.4f} | tầng={lang['tier']}")
    print(f"Thể loại: {genre['value']} | tin cậy={genre['confidence']:.4f} | tầng={genre['tier']}")
    for rank, cand in enumerate(genre.get("top_candidates", []), start=1):
        print(f"  Top-{rank}: {cand['genre_id']} ({cand['probability']:.2%}, điểm={cand['raw_score']})")

    print("\nThông số định dạng phát hiện:")
    for key, spec in report_dict["formatting_specs"].items():
        if spec["value"] is not None:
            print(f"  - {key}: {spec['value']} | tin cậy={spec['confidence']:.4f} | {spec['tier']}")

    consistency_tag = "CONSISTENT" if rubric.get("checksum_match") else rubric["status"]
    print(
        f"\nKiểm toán Rubric: trạng thái={rubric['status']} ({consistency_tag}) | mục={len(rubric['items'])} "
        f"| tổng tính={rubric['computed_total']} | tổng công bố={rubric['declared_total']} "
        f"| lệch={rubric['delta']} | tin cậy={rubric['confidence']:.4f} | {rubric['tier']}"
    )

    if diagrams:
        print(f"\n[CẢNH BÁO HÌNH VẼ] {len(diagrams)} trang PDF bắt buộc xuất PNG soi bằng mắt:")
        for d in diagrams:
            print(
                f"  - {d['source']} trang {d['page']}: text_conf={d['text_confidence']:.4f} "
                f"(ảnh={d['image_count']}, nét vẽ={d['drawing_count']}, cong={d['curve_count']}, chéo={d['diagonal_line_count']})"
            )
    else:
        print("\nTrang hình vẽ cần soi PNG: không phát hiện.")

    print(
        f"\nCổng mệnh đề: chấp nhận={claims_sum['accepted_count']}, "
        f"cần xác nhận={claims_sum['needs_confirmation_count']}, "
        f"giữ/loại={claims_sum['rejected_count']} "
        f"(chặn chưa xác minh={claims_sum['blocked_unverified_count']})"
    )
    print(f"Bằng chứng MMR đã chọn: {len(selected)} đoạn ({used_words}/{budget_words} từ)")

    questions = report_dict["confirmation_questions"]
    if questions:
        print(f"\nCâu hỏi xác nhận ({len(questions)} mục NEEDS_CONFIRMATION):")
        for idx, q in enumerate(questions, start=1):
            print(f"  {idx}. [{q['field']}] {q['question']}")
    else:
        print("\nCâu hỏi xác nhận: không có mục nào ở tầng NEEDS_CONFIRMATION.")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Đánh giá điểm tin cậy đầu vào, kiểm tổng điểm rubric, phát hiện trang sơ đồ "
            "cần soi PNG và chọn lọc bằng chứng bằng MMR."
        )
    )
    parser.add_argument(
        "files",
        nargs="+",
        help="Một hoặc nhiều tệp đầu vào (.pdf, .docx, .txt, .md).",
    )
    parser.add_argument(
        "--rubric",
        default=None,
        help="Đường dẫn tệp rubric riêng (tùy chọn) để đối chiếu chéo với đề bài.",
    )
    parser.add_argument(
        "--query",
        default="",
        help="Truy vấn trọng tâm để lọc bằng chứng tinh gọn bằng MMR.",
    )
    parser.add_argument(
        "--budget-words",
        type=int,
        default=600,
        help="Ngân sách từ tối đa cho tập bằng chứng MMR (mặc định: 600).",
    )
    parser.add_argument(
        "--auto-threshold",
        type=float,
        default=DEFAULT_AUTO_THRESHOLD,
        help="Ngưỡng tự động chấp nhận AUTO_ACCEPT (mặc định: 0.85).",
    )
    parser.add_argument(
        "--confirm-threshold",
        type=float,
        default=DEFAULT_CONFIRM_THRESHOLD,
        help="Ngưỡng tối thiểu cho NEEDS_CONFIRMATION (mặc định: 0.55).",
    )
    parser.add_argument(
        "--json-out",
        default=None,
        help="Đường dẫn tệp JSON xuất báo cáo chi tiết (tùy chọn).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)

    result = analyze_intake(
        input_paths=args.files,
        rubric_path=args.rubric,
        query=args.query,
        budget_words=args.budget_words,
        auto_threshold=args.auto_threshold,
        confirm_threshold=args.confirm_threshold,
    )
    _print_summary(result, budget_words=args.budget_words)

    if args.json_out:
        out_path = pathlib.Path(args.json_out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(
            json.dumps(result, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(f"\nĐã ghi báo cáo JSON: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
