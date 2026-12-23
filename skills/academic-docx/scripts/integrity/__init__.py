"""Gói Kiểm định Liêm chính Học thuật (Academic Integrity Suite) cho Thesis.

Cung cấp bộ công cụ kiểm định độc lập, hoàn toàn trung tính (không phụ thuộc
tên trường hay đường dẫn cá nhân) cho 13 loại tài liệu học thuật `.docx`,
`.dotx`, `.pdf`, `.md`, `.txt`:
- `ingest`: Đọc cấu trúc đa định dạng, dịch OMML sang biểu thức chuẩn, tách
  whitelist mẫu đề/biểu mẫu, giám định pháp y OOXML/PDF (gồm 3 tín hiệu trang
  PDF trên Windows) và phát hiện thủ thuật gian lận chữ ẩn / homoglyph.
- `plagiarism_engine`: Kiểm định đạo văn 7 tầng (Raw/Net Shingles, MOSS
  Winnowing, MinHash + LSH, Seed-and-Extend Exact Span Aligner, TF-IDF đa phân
  giải, Needleman-Wunsch Structural Cadence và Đồng cấu Khái niệm Anh-Việt).
- `ai_detector`: Phân tích văn phong AI hai thấu kính (Prose-Only vs File
  Forensics), cửa sổ 400 từ chống thiên lệch độ dài, độ biến thiên Surprisal
  N-gram, Burstiness câu/đoạn, bộ lọc văn dịch tiếng Việt & tortured phrases.
- `cli`: Giao diện dòng lệnh xuất báo cáo JSON hữu hạn và Markdown tiếng Việt.
"""
from __future__ import annotations

from .ai_detector import analyze_ai_writing
from .ingest import (
    build_reference_whitelist,
    parse_document,
    parse_text_content,
    verify_pdf_read_integrity,
)
from .plagiarism_engine import (
    LSHIndex,
    compare_documents,
    compute_minhash_signature,
    needleman_wunsch_similarity,
    scan_corpus,
    winnow_fingerprints,
)
from .cli import render_markdown_report, run_integrity_audit

__all__ = [
    "LSHIndex",
    "analyze_ai_writing",
    "build_reference_whitelist",
    "compare_documents",
    "compute_minhash_signature",
    "needleman_wunsch_similarity",
    "parse_document",
    "parse_text_content",
    "render_markdown_report",
    "run_integrity_audit",
    "scan_corpus",
    "verify_pdf_read_integrity",
    "winnow_fingerprints",
]
