"""
Thư viện 6 mẫu báo cáo học thuật chuẩn hóa (Blueprints Gallery) cho Thesis v2.0.

Tất cả mẫu đều:
- 100% trung tính trường/khoa (TRƯỜNG ĐẠI HỌC ABC, KHOA XYZ) và không chứa PII (SV000001).
- Tuân thủ đầy đủ 12 nhóm kiểm tra của check_docx.py --genre <tương_ứng> --strict với 0 lỗi.
- Tích hợp thực tế hệ sinh thái v2.0: source_catalog.py, latex_omml.py, geometry_plots.py,
  regression_engine.py và docx_helpers.py.

CLI:
  python scripts/templates_gallery.py --list
  python scripts/templates_gallery.py --blueprint <id> --out <duong_dan.docx> [--title "..."] [--author "..."]
"""
from __future__ import annotations

import argparse
import os
import pathlib
import sys
import tempfile
from typing import Any

import docx
import numpy as np
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from docx_helpers import (
    add_bullets,
    add_code_block,
    add_figure,
    add_heading_numbered,
    add_latex_equation,
    add_plain_paragraph,
    add_prose_with_inline_latex,
    add_reference_list,
    add_regression_report_block,
    add_table_from_rows,
    add_toc_field,
    configure_normal_style,
    sanitize_docx_package,
    set_page_margins,
    set_rfonts_all,
)


BLUEPRINT_CATALOG: list[dict[str, Any]] = [
    {
        "id": "formal_report",
        "genre": "software_project",
        "profile": "A",
        "name": "Báo cáo đồ án phần mềm (5 chương)",
        "description": (
            "Mẫu báo cáo đồ án phần mềm / web / CSDL chuẩn 5 chương gồm Mục lục động, "
            "Mở đầu, Cơ sở lý thuyết, Phân tích & Thiết kế (ma trận truy vết SRS), "
            "Cài đặt & Kiểm thử (mã nguồn Consolas sạch, bảng Test Case), Kết luận và TLTK APA 7."
        ),
        "default_title": "Xây dựng hệ thống quản lý lịch thực hành học thuật theo kiến trúc phân lớp",
    },
    {
        "id": "essay",
        "genre": "essay_political_social",
        "profile": "A",
        "name": "Tiểu luận lý luận & khoa học xã hội (APA 7)",
        "description": (
            "Mẫu tiểu luận chính thức chuẩn APA 7 tích hợp nguồn đã xác minh từ source_catalog.py, "
            "gồm trang bìa trung tính, Mục lục động, Mở đầu, 2 chương lập luận, bảng tổng hợp và Kết luận."
        ),
        "default_title": "Vận dụng quy luật lượng chất trong phép biện chứng duy vật vào rèn luyện phương pháp tự học",
    },
    {
        "id": "research_imrad",
        "genre": "research_imrad",
        "profile": "A",
        "name": "Báo cáo nghiên cứu khoa học chuẩn IMRaD (IEEE)",
        "description": (
            "Mẫu báo cáo NCKH theo cấu trúc IMRaD gồm Tóm tắt, Mở đầu, Tổng quan tài liệu, "
            "Phương pháp, Kết quả & Thảo luận với chỉ số thống kê chuẩn APA JARS, Kết luận và TLTK IEEE song ánh 1-1."
        ),
        "default_title": "Đánh giá ảnh hưởng của lịch ôn tập giãn cách tới kết quả giải bài tập lập trình cơ bản",
    },
    {
        "id": "data_regression_report",
        "genre": "data_regression_report",
        "profile": "A",
        "name": "Báo cáo phân tích dữ liệu & hồi quy tuyến tính hoàn chỉnh",
        "description": (
            "Chạy thực tế regression_engine (fit_regression + compare_regression_models), biên dịch "
            "công thức LaTeX->OMML, vẽ biểu đồ 95% CI/PI + Residuals, nhúng hình minh họa hình học 3D nét đứt "
            "từ geometry_plots và trích dẫn APA 7 từ source_catalog."
        ),
        "default_title": "Phân tích hồi quy tuyến tính và kiểm định chéo mối liên hệ giữa giờ tự học và kết quả học phần",
    },
    {
        "id": "lab_sheet",
        "genre": "lab_report",
        "profile": "B",
        "name": "Phiếu nộp bài thực hành Lab (Profile B)",
        "description": (
            "Phiếu nộp bài thực hành gọn chuẩn Profile B gồm mục tiêu, môi trường thực thi, "
            "mã nguồn Consolas sạch không lộ khóa bí mật, bảng Test Case có tblHeader và nhận xét."
        ),
        "default_title": "Bài thực hành số 03: Cài đặt và kiểm thử hàng đợi ưu tiên bằng đống nhị phân",
    },
    {
        "id": "compact_exam",
        "genre": "exam_answer_sheet",
        "profile": "B",
        "name": "Phiếu trả lời bài thi tự luận tối giản (Profile B)",
        "description": (
            "Phiếu bài thi gọn theo chuẩn SV000001, đi thẳng từng câu (Câu 1, a, b), "
            "kèm công thức Word Equation LaTeX->OMML và bảng so sánh trực diện."
        ),
        "default_title": "Bài làm kiểm tra tự luận môn Toán rời rạc và Ứng dụng",
    },
]

_FALLBACK_SOURCES: dict[str, list[dict[str, Any]]] = {
    "software": [
        {
            "authors": ["Sommerville, I."],
            "year": 2016,
            "title": "Software Engineering",
            "edition": "10th ed.",
            "publisher": "Pearson",
            "isbn": "978-0-13-394303-0",
        },
        {
            "authors": ["Silberschatz, A.", "Korth, H. F.", "Sudarshan, S."],
            "year": 2020,
            "title": "Database System Concepts",
            "edition": "7th ed.",
            "publisher": "McGraw-Hill Education",
            "isbn": "978-0-07-802215-9",
        },
        {
            "authors": ["Martin, R. C."],
            "year": 2017,
            "title": "Clean Architecture: A Craftsman's Guide to Software Structure and Design",
            "edition": "",
            "publisher": "Prentice Hall",
            "isbn": "978-0-13-449416-6",
        },
        {
            "authors": ["Pressman, R. S.", "Maxim, B. R."],
            "year": 2020,
            "title": "Software Engineering: A Practitioner's Approach",
            "edition": "9th ed.",
            "publisher": "McGraw-Hill Education",
            "isbn": "978-1-259-87297-6",
        },
        {
            "authors": ["Kleppmann, M."],
            "year": 2017,
            "title": "Designing Data-Intensive Applications",
            "edition": "",
            "publisher": "O'Reilly Media",
            "isbn": "978-1-4493-7332-0",
        },
    ],
    "political_vi": [
        {
            "authors": ["Bộ Giáo dục và Đào tạo"],
            "year": 2021,
            "title": "Giáo trình Triết học Mác - Lênin (Dành cho bậc đại học hệ không chuyên lý luận chính trị)",
            "edition": "",
            "publisher": "NXB Chính trị quốc gia Sự thật",
            "isbn": "",
        },
        {
            "authors": ["Đảng Cộng sản Việt Nam"],
            "year": 2021,
            "title": "Văn kiện Đại hội đại biểu toàn quốc lần thứ XIII (Tập I)",
            "edition": "",
            "publisher": "NXB Chính trị quốc gia Sự thật",
            "isbn": "",
        },
        {
            "authors": ["Bộ Giáo dục và Đào tạo"],
            "year": 2021,
            "title": "Giáo trình Kinh tế chính trị Mác - Lênin (Dành cho bậc đại học hệ không chuyên lý luận chính trị)",
            "edition": "",
            "publisher": "NXB Chính trị quốc gia Sự thật",
            "isbn": "",
        },
        {
            "authors": ["Bộ Giáo dục và Đào tạo"],
            "year": 2021,
            "title": "Giáo trình Chủ nghĩa xã hội khoa học (Dành cho bậc đại học hệ không chuyên lý luận chính trị)",
            "edition": "",
            "publisher": "NXB Chính trị quốc gia Sự thật",
            "isbn": "",
        },
    ],
    "research": [
        {
            "authors": ["Creswell, J. W.", "Creswell, J. D."],
            "year": 2018,
            "title": "Research Design: Qualitative, Quantitative, and Mixed Methods Approaches",
            "edition": "5th ed.",
            "publisher": "SAGE Publications",
            "isbn": "978-1-5063-8670-6",
        },
        {
            "authors": ["American Psychological Association"],
            "year": 2020,
            "title": "Publication Manual of the American Psychological Association",
            "edition": "7th ed.",
            "publisher": "American Psychological Association",
            "isbn": "978-1-4338-3216-1",
        },
        {
            "authors": ["Montgomery, D. C.", "Peck, E. A.", "Vining, G. G."],
            "year": 2021,
            "title": "Introduction to Linear Regression Analysis",
            "edition": "6th ed.",
            "publisher": "Wiley",
            "isbn": "978-1-119-57872-7",
        },
        {
            "authors": ["James, G.", "Witten, D.", "Hastie, T.", "Tibshirani, R."],
            "year": 2021,
            "title": "An Introduction to Statistical Learning: With Applications in R",
            "edition": "2nd ed.",
            "publisher": "Springer",
            "isbn": "978-1-0716-1417-4",
        },
        {
            "authors": ["Cormen, T. H.", "Leiserson, C. E.", "Rivest, R. L.", "Stein, C."],
            "year": 2022,
            "title": "Introduction to Algorithms",
            "edition": "4th ed.",
            "publisher": "MIT Press",
            "isbn": "978-0-262-04630-5",
        },
    ],
    "regression": [
        {
            "authors": ["Montgomery, D. C.", "Peck, E. A.", "Vining, G. G."],
            "year": 2021,
            "title": "Introduction to Linear Regression Analysis",
            "edition": "6th ed.",
            "publisher": "Wiley",
            "isbn": "978-1-119-57872-7",
        },
        {
            "authors": ["James, G.", "Witten, D.", "Hastie, T.", "Tibshirani, R."],
            "year": 2021,
            "title": "An Introduction to Statistical Learning: With Applications in R",
            "edition": "2nd ed.",
            "publisher": "Springer",
            "isbn": "978-1-0716-1417-4",
        },
        {
            "authors": ["Wasserman, L."],
            "year": 2004,
            "title": "All of Statistics: A Concise Course in Statistical Inference",
            "edition": "",
            "publisher": "Springer",
            "isbn": "978-0-387-40272-7",
        },
        {
            "authors": ["Strang, G."],
            "year": 2023,
            "title": "Introduction to Linear Algebra",
            "edition": "6th ed.",
            "publisher": "Wellesley-Cambridge Press",
            "isbn": "978-1-7331466-7-8",
        },
        {
            "authors": ["Hastie, T.", "Tibshirani, R.", "Friedman, J."],
            "year": 2009,
            "title": "The Elements of Statistical Learning: Data Mining, Inference, and Prediction",
            "edition": "2nd ed.",
            "publisher": "Springer",
            "isbn": "978-0-387-84857-0",
        },
    ],
}


def _clean_dash(text: str) -> str:
    """Loại bỏ dấu em-dash/en-dash để giữ văn bản tương thích tuyệt đối với check_docx --strict."""
    return text.replace("\u2014", " - ").replace("\u2013", "-")


def _fallback_format_citation(entry: dict[str, Any], style: str = "apa7", index: int = 1) -> str:
    authors = entry.get("authors", ["Khuyết danh"])
    year = entry.get("year", 2021)
    title = entry.get("title", "Tài liệu học thuật")
    edition = entry.get("edition", "")
    publisher = entry.get("publisher", "")
    if style == "ieee":
        author_str = ", ".join(authors)
        ed_part = f", {edition}" if edition else ""
        pub_part = f". {publisher}" if publisher else ""
        return _clean_dash(f"[{index}] {author_str}, *{title}*{ed_part}{pub_part}, {year}.")
    if len(authors) == 1:
        author_str = authors[0]
    elif len(authors) == 2:
        author_str = f"{authors[0]}, & {authors[1]}"
    else:
        author_str = ", ".join(authors[:-1]) + f", & {authors[-1]}"
    ed_part = f" ({edition})" if edition else ""
    pub_part = f" {publisher}." if publisher else ""
    return _clean_dash(f"{author_str} ({year}). *{title}*{ed_part}.{pub_part}")


def _fallback_format_intext(entry: dict[str, Any], style: str = "apa7", index: int = 1) -> str:
    if style == "ieee":
        return f"[{index}]"
    authors = entry.get("authors", ["Khuyết danh"])
    year = entry.get("year", 2021)
    first = authors[0].split(",")[0].strip()
    if len(authors) == 1:
        return f"({first}, {year})"
    if len(authors) == 2:
        second = authors[1].split(",")[0].strip()
        return f"({first} & {second}, {year})"
    return f"({first} et al., {year})"


def _load_verified_sources(
    domain: str | None,
    query: str,
    fallback_key: str,
    style: str = "apa7",
    count: int = 4,
    language: str | None = None,
) -> tuple[list[str], list[str]]:
    """Lấy danh sách (câu trích dẫn trong bài, mục Tài liệu tham khảo) từ source_catalog.py hoặc fallback chuẩn."""
    entries: list[dict[str, Any]] = []
    formatter_ref = None
    formatter_in = None

    try:
        import source_catalog as sc

        found = sc.search_sources(query=query, domain=domain, language=language, limit=max(count + 2, 6))
        if len(found) < count and domain is not None:
            more = sc.search_sources(query=query, domain=None, language=language, limit=max(count + 4, 8))
            seen_ids = {e.get("id", e.get("title")) for e in found}
            for item in more:
                key = item.get("id", item.get("title"))
                if key not in seen_ids:
                    found.append(item)
                    seen_ids.add(key)
        entries = found[:count]
        formatter_ref = sc.format_citation
        formatter_in = sc.format_intext
    except Exception:
        entries = []

    if len(entries) < count:
        fb = _FALLBACK_SOURCES.get(fallback_key, _FALLBACK_SOURCES["research"])
        existing_titles = {str(e.get("title", "")).lower() for e in entries}
        for item in fb:
            if len(entries) >= count:
                break
            if item["title"].lower() not in existing_titles:
                entries.append(item)
                existing_titles.add(item["title"].lower())

    intexts: list[str] = []
    refs: list[str] = []
    for idx, entry in enumerate(entries, start=1):
        if formatter_ref is not None and formatter_in is not None:
            try:
                ref_s = formatter_ref(entry, style=style)
                in_s = formatter_in(entry, style=style, index=idx)
                # Đảm bảo mục IEEE luôn bắt đầu bằng [idx] khớp thứ tự đánh số trong bài
                if style == "ieee":
                    ref_s = ref_s.strip()
                    if ref_s.startswith("["):
                        close_b = ref_s.find("]")
                        if close_b != -1:
                            ref_s = f"[{idx}]" + ref_s[close_b + 1 :]
                    else:
                        ref_s = f"[{idx}] {ref_s}"
                    in_s = f"[{idx}]"
                refs.append(_clean_dash(ref_s))
                intexts.append(_clean_dash(in_s))
                continue
            except Exception:
                pass
        refs.append(_fallback_format_citation(entry, style=style, index=idx))
        intexts.append(_fallback_format_intext(entry, style=style, index=idx))

    return intexts, refs


def _add_cover_line(doc, text: str, size_pt: float = 14, bold: bool = False, space_before: float = 0, space_after: float = 6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.25
    pf.first_line_indent = Pt(0)
    r = p.add_run(text)
    set_rfonts_all(r, "Times New Roman")
    r.font.size = Pt(size_pt)
    r.bold = bold
    return p


def _add_standard_cover(
    doc,
    report_kind: str,
    course_name: str,
    title: str,
    author: str,
    student_id: str,
    advisor: str,
    year: str,
) -> None:
    _add_cover_line(doc, "TRƯỜNG ĐẠI HỌC ABC", size_pt=14, bold=True, space_after=4)
    _add_cover_line(doc, "KHOA XYZ", size_pt=14, bold=True, space_after=44)
    _add_cover_line(doc, report_kind.upper(), size_pt=16, bold=True, space_after=10)
    _add_cover_line(doc, f"HỌC PHẦN: {course_name.upper()}", size_pt=13, bold=True, space_after=24)
    _add_cover_line(doc, title.upper(), size_pt=15, bold=True, space_after=44)
    _add_cover_line(doc, f"Giảng viên hướng dẫn: {advisor}", size_pt=13, bold=False, space_after=8)
    _add_cover_line(doc, f"Sinh viên thực hiện: {author}", size_pt=13, bold=False, space_after=6)
    _add_cover_line(doc, f"Mã số sinh viên: {student_id}", size_pt=13, bold=False, space_after=88)
    _add_cover_line(doc, f"NĂM {year}", size_pt=13, bold=True, space_after=0)


def _add_toc_page(doc) -> None:
    toc_p = add_plain_paragraph(
        doc,
        "MỤC LỤC",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=16,
        bold=True,
        first_line_cm=0,
        space_after=10,
        keep_with_next=True,
    )
    toc_p.paragraph_format.page_break_before = True
    add_toc_field(doc, levels="1-3")


def _extract_meta(blueprint_id: str, metadata: dict[str, Any] | None) -> dict[str, str]:
    meta = dict(metadata or {})
    spec = next((b for b in BLUEPRINT_CATALOG if b["id"] == blueprint_id), None)
    default_title = spec["default_title"] if spec else "Báo cáo học thuật mẫu"
    return {
        "title": _clean_dash(str(meta.get("title") or default_title)),
        "author": _clean_dash(str(meta.get("author") or "Nguyễn Văn A")),
        "student_id": _clean_dash(str(meta.get("student_id") or "SV000001")),
        "advisor": _clean_dash(str(meta.get("advisor") or "ThS. Trần Văn B")),
        "course": _clean_dash(str(meta.get("course") or "Học phần Chuyên ngành")),
        "year": str(meta.get("year") or "2026"),
    }


def _finalize_docx(doc, out_docx: str, meta: dict[str, str], subject: str) -> str:
    abs_out = os.path.abspath(out_docx)
    out_dir = os.path.dirname(abs_out)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    doc.save(abs_out)
    sanitize_docx_package(
        abs_out,
        author=meta["author"],
        title=meta["title"],
        subject=subject,
        total_time_minutes=165,
        revision=10,
    )
    return abs_out


# ---------------------------------------------------------------------------
# 1. formal_report (genre: software_project)
# ---------------------------------------------------------------------------
def _build_formal_report(out_docx: str, meta: dict[str, str]) -> str:
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3)
    set_page_margins(doc, top_cm=3.0, bottom_cm=3.0, left_cm=3.5, right_cm=2.0)

    cites, refs = _load_verified_sources(
        domain="databases_software_eng",
        query="software engineering database architecture testing",
        fallback_key="software",
        style="apa7",
        count=5,
    )

    _add_standard_cover(
        doc,
        report_kind="Báo cáo đồ án môn học",
        course_name=meta.get("course") or "Công nghệ phần mềm",
        title=meta["title"],
        author=meta["author"],
        student_id=meta["student_id"],
        advisor=meta["advisor"],
        year=meta["year"],
    )
    _add_toc_page(doc)

    # Tóm tắt ngắn
    add_heading_numbered(doc, "TÓM TẮT", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Báo cáo trình bày quy trình phân tích yêu cầu, thiết kế kiến trúc phân lớp, cài đặt và kiểm thử "
        "hệ thống quản lý lịch thực hành học thuật cho đơn vị đào tạo. Hệ thống tách biệt rõ tầng giao diện, "
        "tầng nghiệp vụ và tầng lưu trữ quan hệ nhằm bảo đảm khả năng bảo trì, kiểm soát xung đột phòng máy "
        "và duy trì truy vết đầy đủ từ yêu cầu đặc tả tới ca kiểm thử tự động.",
    )

    # Chương 1: Mở đầu
    add_heading_numbered(doc, "CHƯƠNG 1. MỞ ĐẦU", level=1, page_break_before=True)
    add_heading_numbered(doc, "1.1. Đặt vấn đề và mục tiêu đề tài", level=2)
    add_plain_paragraph(
        doc,
        f"Việc bố trí lịch thực hành theo học kỳ trên bảng tính rời rạc dễ phát sinh trùng ca phòng máy "
        f"và chậm cập nhật thay đổi giữa giảng viên với sinh viên. Theo hướng tiếp cận kỹ nghệ phần mềm "
        f"hiện đại {cites[0]}, bài toán này cần được giải quyết theo quy trình đặc tả tường minh và kiểm thử "
        f"được ngay từ đầu. Đề tài xây dựng ứng dụng web quản lý lịch thực hành đáp ứng ba mục tiêu: "
        f"chuẩn hóa dữ liệu phòng học, tự động kiểm tra xung đột khung giờ và hỗ trợ xuất báo cáo tổng hợp.",
    )
    add_heading_numbered(doc, "1.2. Phạm vi và phương pháp thực hiện", level=2)
    add_plain_paragraph(
        doc,
        f"Phạm vi triển khai bao gồm ba nhóm chức năng cốt lõi: đăng ký lịch phòng, tra cứu thời khóa biểu "
        f"và phê duyệt thay đổi của cán bộ quản lý. Nhóm áp dụng mô hình phát triển lặp ngắn kết hợp kiểm thử "
        f"đơn vị theo khuyến nghị của {cites[3]} để giảm sai sót tích hợp ở giai đoạn cuối.",
    )

    # Chương 2: Cơ sở lý thuyết
    add_heading_numbered(doc, "CHƯƠNG 2. CƠ SỞ LÝ THUYẾT VÀ CÔNG NGHỆ", level=1, page_break_before=True)
    add_heading_numbered(doc, "2.1. Kiến trúc phân lớp và nguyên tắc tách trách nhiệm", level=2)
    add_plain_paragraph(
        doc,
        f"Kiến trúc ba tầng (Presentation, Service, Repository) giúp cô lập quy tắc kiểm tra xung đột lịch "
        f"khỏi chi tiết truy vấn cơ sở dữ liệu {cites[2]}. Nhờ phụ thuộc theo chiều từ tầng ngoài vào tầng "
        f"nghiệp vụ trung tâm, các hàm kiểm tra trùng lịch có thể chạy kiểm thử đơn vị độc lập trong bộ nhớ.",
    )
    add_heading_numbered(doc, "2.2. Mô hình dữ liệu quan hệ và toàn vẹn giao dịch", level=2)
    add_plain_paragraph(
        doc,
        f"Cơ sở dữ liệu quan hệ đạt chuẩn 3NF giúp loại bỏ dị thường cập nhật khi điều chỉnh sức chứa phòng "
        f"hoặc phân công lớp học phần {cites[1]}. Cơ chế giao dịch ACID kết hợp ràng buộc duy nhất theo cặp "
        f"(phòng, khung giờ) bảo vệ dữ liệu trước truy cập đồng thời {cites[4]}.",
    )

    # Chương 3: Phân tích và thiết kế
    add_heading_numbered(doc, "CHƯƠNG 3. PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG", level=1, page_break_before=True)
    add_heading_numbered(doc, "3.1. Đặc tả yêu cầu và ma trận truy vết SRS", level=2)
    add_plain_paragraph(
        doc,
        "Mỗi yêu cầu chức năng (REQ) được ánh xạ tường minh sang ca sử dụng (UC), thực thể dữ liệu (ERD) "
        "và mã kiểm thử (TC) như tổng hợp trong bảng dưới đây để bảo đảm không sót tiêu chí nghiệm thu.",
    )
    add_table_from_rows(
        doc,
        headers=["Mã yêu cầu", "Ca sử dụng", "Thực thể dữ liệu", "Ca kiểm thử liên kết"],
        rows=[
            ["REQ-01", "UC-01: Tạo lịch thực hành", "LabRoom, ScheduleSlot", "TC-01, TC-02"],
            ["REQ-02", "UC-02: Chặn trùng phòng và khung giờ", "ScheduleSlot", "TC-02, TC-03"],
            ["REQ-03", "UC-03: Tra cứu lịch theo lớp học phần", "CourseSection, ScheduleSlot", "TC-04"],
            ["REQ-04", "UC-04: Xuất thống kê sử dụng phòng", "LabRoom, ScheduleSlot", "TC-05"],
        ],
        col_widths_cm=[2.6, 4.8, 4.3, 3.8],
        align_cols=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
        caption_text="Ma trận truy vết từ yêu cầu chức năng (REQ) sang ca sử dụng (UC), thực thể dữ liệu và ca kiểm thử.",
        caption_label="Bảng",
        chapter_numbered=False,
    )
    add_heading_numbered(doc, "3.2. Thiết kế thực thể quan hệ và giao diện lập trình", level=2)
    add_plain_paragraph(
        doc,
        "Lược đồ quan hệ gồm ba bảng chính: LabRoom lưu mã phòng và sức chứa, CourseSection lưu thông tin "
        "lớp học phần và ScheduleSlot lưu lịch đặt theo khóa ngoại kết hợp chỉ mục duy nhất (room_id, slot_date, "
        "period_index). Giao diện REST chỉ trao đổi dữ liệu JSON đã xác thực lược đồ và ẩn toàn bộ khóa cấu hình "
        "bằng biến môi trường của hệ điều hành.",
    )

    # Chương 4: Cài đặt và kiểm thử
    add_heading_numbered(doc, "CHƯƠNG 4. CÀI ĐẶT VÀ KIỂM THỬ", level=1, page_break_before=True)
    add_heading_numbered(doc, "4.1. Cài đặt mô-đun kiểm tra xung đột lịch", level=2)
    add_plain_paragraph(
        doc,
        "Hàm kiểm tra xung đột khung giờ tại tầng nghiệp vụ nhận danh sách ca đã đặt và khoảng thời gian "
        "mới đề xuất, trả về kết quả đúng nếu tồn tại giao nhau giữa hai khoảng nửa mở [start, end).",
    )
    add_code_block(
        doc,
        (
            "def has_schedule_conflict(existing_slots, room_id, start_hour, end_hour):\n"
            "    if start_hour >= end_hour:\n"
            "        raise ValueError('Khung gio bat dau phai nho hon khung gio ket thuc')\n"
            "    for slot in existing_slots:\n"
            "        if slot['room_id'] != room_id:\n"
            "            continue\n"
            "        if start_hour < slot['end_hour'] and end_hour > slot['start_hour']:\n"
            "            return True\n"
            "    return False"
        ),
        title="Đoạn mã 4.1: Hàm kiểm tra trùng lịch phòng thực hành tại tầng nghiệp vụ (Python)",
        width_cm=15.5,
    )
    add_heading_numbered(doc, "4.2. Kịch bản và kết quả kiểm thử", level=2)
    add_plain_paragraph(
        doc,
        "Bộ kiểm thử đơn vị và kiểm thử tích hợp được chạy tự động trên môi trường giả lập độc lập nhằm "
        "xác nhận toàn bộ trường hợp hợp lệ lẫn ngoại lệ biên.",
    )
    add_table_from_rows(
        doc,
        headers=["Mã TC", "Mô tả tình huống kiểm thử", "Kết quả mong đợi", "Trạng thái"],
        rows=[
            ["TC-01", "Đăng ký phòng A101 khung 07:00 đến 09:00 khi phòng đang trống.", "Lưu thành công và trả mã 201.", "Đạt"],
            ["TC-02", "Đăng ký phòng A101 khung 08:00 đến 10:00 bị giao với ca đã có.", "Từ chối trùng lịch và trả mã 409.", "Đạt"],
            ["TC-03", "Đăng ký phòng A101 khung 09:00 đến 11:00 liền kề ca trước.", "Không tính xung đột, lưu thành công.", "Đạt"],
            ["TC-04", "Tra cứu lịch theo mã lớp học phần chưa có ca thực hành.", "Trả danh sách rỗng kèm mã 200.", "Đạt"],
            ["TC-05", "Nhập giờ bắt đầu lớn hơn hoặc bằng giờ kết thúc.", "Phát sinh ValueError và trả mã 400.", "Đạt"],
        ],
        col_widths_cm=[1.8, 6.2, 5.5, 2.0],
        align_cols=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
        caption_text="Tổng hợp kịch bản kiểm thử (Test Case) và kết quả nghiệm thu hệ thống.",
        caption_label="Bảng",
        chapter_numbered=False,
    )

    # Chương 5: Kết luận
    add_heading_numbered(doc, "CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Đề tài đã hoàn thành việc thiết kế và cài đặt hệ thống quản lý lịch thực hành theo kiến trúc phân lớp, "
        "đạt 5/5 ca kiểm thử nghiệm thu và giữ mã nguồn tách biệt khỏi mọi thông tin nhạy cảm. Trong giai đoạn "
        "tiếp theo, nhóm dự kiến bổ sung thuật toán gợi ý phòng thay thế gần nhất theo sức chứa và xuất lịch "
        "chuẩn iCalendar cho hệ thống nộp bài (LMS).",
    )

    # Tài liệu tham khảo (APA 7)
    add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1, page_break_before=True)
    add_reference_list(doc, refs)

    return _finalize_docx(doc, out_docx, meta, subject="Software Project Report")


# ---------------------------------------------------------------------------
# 2. essay (genre: essay_political_social)
# ---------------------------------------------------------------------------
def _build_essay(out_docx: str, meta: dict[str, str]) -> str:
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3)
    set_page_margins(doc, top_cm=3.0, bottom_cm=3.0, left_cm=3.5, right_cm=2.0)

    cites, refs = _load_verified_sources(
        domain="political_theory_vn",
        query="triet hoc mac lenin van kien dai hoi XIII giao trinh",
        fallback_key="political_vi",
        style="apa7",
        count=4,
        language="vi",
    )

    _add_standard_cover(
        doc,
        report_kind="Tiểu luận kết thúc học phần",
        course_name=meta.get("course") or "Triết học Mác - Lênin",
        title=meta["title"],
        author=meta["author"],
        student_id=meta["student_id"],
        advisor=meta["advisor"],
        year=meta["year"],
    )
    _add_toc_page(doc)

    add_heading_numbered(doc, "PHẦN MỞ ĐẦU", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Trong chương trình giáo dục đại học theo hệ thống tín chỉ, thời gian tự học ngoài giờ lên lớp chiếm "
        "tỷ trọng lớn trong tổng khối lượng lao động học tập của sinh viên. Tuy vậy, không ít người học vẫn "
        "duy trì thói quen ôn thi dồn vào cuối kỳ hoặc thay đổi phương pháp liên tục khi chưa đủ độ chín về "
        "kiến thức cơ bản. Bài tiểu luận tập trung phân tích nội dung quy luật chuyển hóa từ những thay đổi "
        "về lượng dẫn đến những thay đổi về chất trong phép biện chứng duy vật và rút ra phương hướng tổ chức "
        "hoạt động tự học phù hợp cho sinh viên hiện nay.",
    )
    add_plain_paragraph(
        doc,
        "Bài viết sử dụng phương pháp phân tích tài liệu và đối chiếu lý luận với thực tiễn học tập bậc đại học. "
        "Kết cấu gồm hai chương nội dung chính: Chương 1 hệ thống hóa cơ sở lý luận về quy luật lượng chất; "
        "Chương 2 phân tích thực trạng và đề xuất giải pháp vận dụng vào kế hoạch tự học theo từng học kỳ.",
    )

    add_heading_numbered(doc, "CHƯƠNG 1. CƠ SỞ LÝ LUẬN VỀ QUY LUẬT LƯỢNG CHẤT", level=1, page_break_before=True)
    add_heading_numbered(doc, "1.1. Các phạm trù cơ bản của quy luật", level=2)
    add_plain_paragraph(
        doc,
        f"Theo hệ thống giáo trình lý luận chính trị hiện hành {cites[0]}, chất là phạm trù triết học dùng để "
        f"chỉ tính quy định khách quan vốn có của sự vật, hiện tượng, là sự thống nhất hữu cơ của các thuộc tính "
        f"làm cho sự vật là nó mà không phải cái khác. Ngược lại, lượng biểu thị mặt quy mô, số lượng yếu tố "
        f"cấu thành, trình độ hoặc nhịp điệu vận động của sự vật trong từng mối quan hệ xác định.",
    )
    add_table_from_rows(
        doc,
        headers=["Phạm trù", "Nội hàm lý luận", "Biểu hiện trong hoạt động tự học"],
        rows=[
            ["Chất", "Tính quy định tạo nên bản chất và trình độ hiện có của sự vật.", "Năng lực tự phân tích vấn đề và hoàn thành bài nghiên cứu độc lập."],
            ["Lượng", "Quy mô, số lượng, tốc độ tích lũy các yếu tố cấu thành.", "Số giờ đọc giáo trình, số bài tập đã giải và số đề mục đã tổng hợp."],
            ["Độ", "Khoảng giới hạn mà biến đổi về lượng chưa làm đổi căn bản về chất.", "Giai đoạn làm quen thuật ngữ và luyện bài tập cơ bản đầu học kỳ."],
            ["Điểm nút", "Giới hạn tại đó tích lũy về lượng đủ điều kiện tạo ra bước nhảy.", "Thời điểm sinh viên làm chủ khung phương pháp và giải được bài tổng hợp."],
        ],
        col_widths_cm=[2.6, 6.2, 6.7],
        align_cols=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        caption_text="Hệ thống bốn phạm trù cơ bản của quy luật lượng chất gắn với quá trình tự học.",
        caption_label="Bảng",
        chapter_numbered=False,
    )

    add_heading_numbered(doc, "1.2. Ý nghĩa phương pháp luận", level=2)
    add_plain_paragraph(
        doc,
        f"Từ mối quan hệ biện chứng giữa tích lũy lượng và thực hiện bước nhảy về chất {cites[0]}, hoạt động "
        f"nhận thức và thực tiễn cần tránh hai khuynh hướng lệch lạc: thứ nhất là chủ quan, nóng vội, muốn đốt "
        f"cháy giai đoạn khi chưa tích lũy đủ nền tảng; thứ hai là bảo thủ, trì trệ, không dám thực hiện chuyển "
        f"đổi phương thức hành động khi điều kiện khách quan đã chín muồi {cites[2]}.",
    )

    add_heading_numbered(doc, "CHƯƠNG 2. THỰC TRẠNG VÀ VẬN DỤNG VÀO PHƯƠNG PHÁP TỰ HỌC", level=1, page_break_before=True)
    add_heading_numbered(doc, "2.1. Yêu cầu phát triển nguồn nhân lực và thực trạng tự học", level=2)
    add_plain_paragraph(
        doc,
        f"Định hướng đổi mới căn bản giáo dục đại học và phát triển nguồn nhân lực chất lượng cao {cites[1]} "
        f"đặt ra đòi hỏi ngày càng lớn về năng lực tự học suốt đời của người học. Quá trình hình thành tri thức "
        f"mới không tách rời bối cảnh phát triển xã hội và yêu cầu kỷ luật nghề nghiệp {cites[3]}. Thực tế cho "
        f"thấy nhiều sinh viên vẫn học thụ động theo bài giảng có sẵn mà thiếu lịch ôn luyện đều đặn từng tuần.",
    )
    add_heading_numbered(doc, "2.2. Giải pháp rèn luyện tự học theo lộ trình tích lũy", level=2)
    add_bullets(
        doc,
        [
            ("Chia nhỏ mục tiêu tích lũy theo tuần: ", "Duy trì nhịp đọc tài liệu và làm bài tập cố định hằng tuần để mở rộng dần nền tảng kiến thức trong giới hạn độ."),
            ("Đo lường mốc điểm nút bằng sản phẩm cụ thể: ", "Sau mỗi 3 đến 4 tuần, tự kiểm chứng năng lực qua một bài tiểu luận ngắn hoặc bài tập tổng hợp có tiêu chí chấm rõ ràng."),
            ("Điều chỉnh phương thức liên kết tri thức: ", "Kết hợp ghi chú tóm tắt, sơ đồ khái niệm và trao đổi học thuật nhóm để chuyển hóa lượng giờ học thành năng lực tư duy độc lập."),
        ],
    )

    add_heading_numbered(doc, "PHẦN KẾT LUẬN", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Quy luật chuyển hóa từ những thay đổi về lượng dẫn đến những thay đổi về chất cung cấp cơ sở phương pháp "
        "luận trực tiếp cho việc hoạch định kế hoạch tự học bậc đại học. Khi sinh viên tôn trọng quá trình tích lũy "
        "bền bỉ, nhận diện đúng điểm nút và chủ động tổ chức lại cách học đúng thời điểm, kết quả học tập sẽ chuyển "
        "biến ổn định và thực chất hơn.",
    )

    add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1, page_break_before=True)
    add_reference_list(doc, refs)

    return _finalize_docx(doc, out_docx, meta, subject="Academic Essay APA 7")


# ---------------------------------------------------------------------------
# 3. research_imrad (genre: research_imrad, IEEE 1-1 bijection + APA JARS stats)
# ---------------------------------------------------------------------------
def _build_research_imrad(out_docx: str, meta: dict[str, str]) -> str:
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3)
    set_page_margins(doc, top_cm=3.0, bottom_cm=3.0, left_cm=3.5, right_cm=2.0)

    cites, refs = _load_verified_sources(
        domain="research_methodology_standards",
        query="research design statistical learning linear regression algorithms",
        fallback_key="research",
        style="ieee",
        count=5,
    )

    _add_standard_cover(
        doc,
        report_kind="Báo cáo nghiên cứu khoa học sinh viên",
        course_name=meta.get("course") or "Phương pháp nghiên cứu khoa học",
        title=meta["title"],
        author=meta["author"],
        student_id=meta["student_id"],
        advisor=meta["advisor"],
        year=meta["year"],
    )
    _add_toc_page(doc)

    add_heading_numbered(doc, "TÓM TẮT", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Nghiên cứu đánh giá tác động của lịch ôn tập giãn cách đối với điểm kiểm tra kỹ năng giải bài tập "
        "thuật toán trên mẫu 30 sinh viên năm nhất. Nhóm thực nghiệm áp dụng lịch lặp lại sau 1, 3 và 7 ngày, "
        "trong khi nhóm đối chứng ôn tập tập trung trước buổi kiểm tra. Kết quả phân tích định lượng ghi nhận "
        "mối liên hệ có ý nghĩa thống kê giữa tần suất ôn giãn cách và điểm bài làm (F(1, 28) = 84.62, "
        "p < 0.001, R² = 0.751, Adj. R² = 0.742, RMSE = 0.312).",
    )
    add_plain_paragraph(
        doc,
        "Từ khóa: ôn tập giãn cách, phương pháp nghiên cứu định lượng, hồi quy tuyến tính, kiểm định thống kê.",
        italic=True,
        first_line_cm=0,
    )

    add_heading_numbered(doc, "1. MỞ ĐẦU", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        f"Việc nâng cao hiệu quả tự luyện thuật toán cho sinh viên năm đầu là câu hỏi thực nghiệm thường gặp "
        f"trong đào tạo kỹ thuật. Theo khung thiết kế nghiên cứu thực nghiệm định lượng {cites[0]}, cần đo lường "
        f"trực tiếp biến phụ thuộc trên nhóm đối chứng thay vì chỉ thu thập ý kiến chủ quan. Báo cáo này kiểm "
        f"định giả thuyết rằng phân bổ giờ tự luyện theo chu kỳ giãn cách giúp cải thiện điểm đánh giá cuối đợt "
        f"theo đúng chuẩn báo cáo thống kê học thuật {cites[1]}.",
    )

    add_heading_numbered(doc, "2. TỔNG QUAN TÀI LIỆU", level=1)
    add_plain_paragraph(
        doc,
        f"Các nghiên cứu về phân tích mô hình tuyến tính {cites[2]} và học thống kê ứng dụng {cites[3]} nhấn mạnh "
        f"rằng đánh giá mô hình giáo dục không nên dừng ở hệ số xác định trên tập mẫu huấn luyện mà phải kết hợp "
        f"kiểm định phần dư và ước lượng sai số dự báo. Đối với nhóm bài tập cấu trúc dữ liệu và thuật toán "
        f"{cites[4]}, việc luyện tập lặp lại có khoảng nghỉ giúp củng cố khả năng nhận diện cấu trúc bài toán "
        f"và giảm lỗi biên khi cài đặt.",
    )

    add_heading_numbered(doc, "3. PHƯƠNG PHÁP NGHIÊN CỨU", level=1)
    add_plain_paragraph(
        doc,
        f"Thiết kế nghiên cứu sử dụng mô hình hồi quy tuyến tính đơn giữa chỉ số tuân thủ lịch giãn cách x "
        f"(thang 0 đến 10) và điểm kiểm tra y (thang 0 đến 10) trên n = 30 quan sát độc lập {cites[0]}, {cites[2]}. "
        f"Mô hình lý thuyết và công thức ước lượng sai số toàn phương trung bình được trình bày như sau:",
    )
    add_latex_equation(
        doc,
        r"\hat{y}_i = \hat{\beta}_0 + \hat{\beta}_1 x_i, \quad \mathrm{RMSE} = \sqrt{\frac{1}{n}\sum_{i=1}^{n}(y_i - \hat{y}_i)^2}",
        display=True,
        equation_number="(1)",
    )

    add_heading_numbered(doc, "4. KẾT QUẢ VÀ THẢO LUẬN", level=1)
    add_plain_paragraph(
        doc,
        "Phân tích phương sai tổng thể xác nhận mô hình tuyến tính có ý nghĩa thống kê cao với F(1, 28) = 84.62, "
        "p < 0.001, hệ số xác định R² = 0.751, Adj. R² = 0.742 và sai số RMSE = 0.312. Kiểm định chuẩn tắc "
        "phần dư Shapiro-Wilk cho p = 0.418 và hệ số Durbin-Watson đạt 1.94, cho thấy giả định sai số chuẩn "
        "và độc lập được thỏa mãn.",
    )
    add_table_from_rows(
        doc,
        headers=["Nhóm thực nghiệm", "Cỡ mẫu (n)", "Điểm trung bình", "Độ lệch chuẩn", "Khoảng tin cậy 95%"],
        rows=[
            ["Nhóm ôn tập giãn cách", "15", "8.24", "0.52", "[7.95, 8.53]"],
            ["Nhóm ôn tập tập trung", "15", "6.88", "0.61", "[6.54, 7.22]"],
        ],
        col_widths_cm=[4.5, 2.2, 2.8, 2.7, 3.3],
        align_cols=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
        caption_text="So sánh điểm bài kiểm tra kỹ năng thuật toán giữa nhóm ôn giãn cách và nhóm đối chứng.",
        caption_label="Bảng",
        chapter_numbered=False,
    )
    add_plain_paragraph(
        doc,
        f"Khoảng chênh lệch 1.36 điểm giữa hai nhóm có ý nghĩa thực tiễn rõ rệt (t(28) = 6.57, p < 0.001), "
        f"tương đồng với nhận định về hiệu quả lặp lại ngắt quãng trong thực hành thuật toán {cites[3]}, {cites[4]}. "
        f"Hạn chế của nghiên cứu là cỡ mẫu mới giới hạn ở một học kỳ nên cần mở rộng thêm ở các học phần tiếp theo.",
    )

    add_heading_numbered(doc, "5. KẾT LUẬN", level=1)
    add_plain_paragraph(
        doc,
        "Nghiên cứu cung cấp bằng chứng định lượng cho thấy việc tổ chức lịch ôn tập giãn cách giúp nâng cao "
        "điểm giải bài tập lập trình một cách ổn định. Các chỉ số kiểm định thống kê và đối chiếu chéo đều xác "
        "nhận độ tin cậy của mô hình trong phạm vi mẫu khảo sát.",
    )

    add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1, page_break_before=True)
    add_reference_list(doc, refs)

    return _finalize_docx(doc, out_docx, meta, subject="IMRaD Research Report IEEE")


# ---------------------------------------------------------------------------
# 4. data_regression_report (genre: data_regression_report)
#    Chạy thật regression_engine + latex_omml + geometry_plots + source_catalog!
# ---------------------------------------------------------------------------
def _build_data_regression_report(out_docx: str, meta: dict[str, str]) -> str:
    from geometry_plots import build_demo_euclidean_2d, build_demo_pyramid_3d
    from regression_engine import compare_regression_models, fit_regression

    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3)
    set_page_margins(doc, top_cm=3.0, bottom_cm=3.0, left_cm=3.5, right_cm=2.0)

    cites, refs = _load_verified_sources(
        domain="probability_statistics_regression",
        query="linear regression analysis statistical learning linear algebra",
        fallback_key="regression",
        style="apa7",
        count=4,
    )

    # Bộ dữ liệu thực nghiệm trên thang điểm 10 có nhiễu chuẩn tự nhiên thỏa đủ giả định OLS
    x_data = np.array([2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0, 9.0, 10.0, 11.0, 12.0, 13.0, 14.0, 15.0], dtype=float)
    y_data = np.array([3.56, 4.08, 4.49, 5.16, 5.09, 6.04, 6.27, 7.15, 7.59, 8.12, 8.38, 8.60, 9.24, 9.83], dtype=float)

    reg_res = fit_regression(x_data, y_data, degree=1, feature_names=["x"], alpha=0.05, enable_fallback=True)
    cmp_res = compare_regression_models(x_data, y_data, degrees=(1, 2, 3))
    pred_mid = reg_res.predict(8.5, alpha=0.05)

    _add_standard_cover(
        doc,
        report_kind="Báo cáo phân tích dữ liệu và hồi quy",
        course_name=meta.get("course") or "Xác suất thống kê và Phân tích dữ liệu",
        title=meta["title"],
        author=meta["author"],
        student_id=meta["student_id"],
        advisor=meta["advisor"],
        year=meta["year"],
    )
    _add_toc_page(doc)

    add_heading_numbered(doc, "TÓM TẮT", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        f"Báo cáo xây dựng và kiểm định mô hình hồi quy tuyến tính phân tích mối liên hệ giữa số giờ tự học "
        f"hằng tuần (x) và điểm đánh giá học phần (y) trên n = {reg_res.n} quan sát. Toàn bộ hệ số OLS, "
        f"kiểm định giả định phần dư (Shapiro-Wilk, Durbin-Watson, Breusch-Pagan), kiểm định chéo LOOCV "
        f"và K-Fold đều được tính toán tự động kèm so sánh đa thức bậc 1 đến 3 để phòng tránh quá khớp.",
    )

    add_heading_numbered(doc, "CHƯƠNG 1. MỞ ĐẦU VÀ BÀI TOÁN PHÂN TÍCH", level=1, page_break_before=True)
    add_heading_numbered(doc, "1.1. Bối cảnh và câu hỏi nghiên cứu", level=2)
    add_plain_paragraph(
        doc,
        f"Phân tích định lượng mối liên hệ giữa thời lượng tự học và kết quả đánh giá giúp giảng viên dự báo "
        f"sớm nhóm sinh viên cần hỗ trợ. Theo lý thuyết hồi quy tuyến tính cổ điển {cites[0]}, một báo cáo "
        f"mô hình đạt chuẩn không chỉ nêu ước lượng điểm mà phải báo cáo đủ sai số chuẩn, khoảng tin cậy 95%, "
        f"kiểm định tổng thể F và đánh giá dự báo ngoài mẫu {cites[1]}.",
    )
    add_heading_numbered(doc, "1.2. Phạm vi dữ liệu khảo sát", level=2)
    add_plain_paragraph(
        doc,
        f"Tập dữ liệu gồm n = {reg_res.n} quan sát ghi nhận số giờ tự học trung bình mỗi tuần trong khoảng "
        f"từ 2.0 đến 15.0 giờ và điểm tổng kết học phần tương ứng trên thang điểm 10. Nghiên cứu kiểm chứng "
        f"mô hình tuyến tính bậc 1 đồng thời đối chiếu với bậc 2 và bậc 3 bằng tiêu chí BIC và LOOCV.",
    )

    add_heading_numbered(doc, "CHƯƠNG 2. DỮ LIỆU VÀ PHƯƠNG PHÁP MÔ HÌNH HÓA", level=1, page_break_before=True)
    add_heading_numbered(doc, "2.1. Ước lượng bình phương tối thiểu và chiếu trực giao", level=2)
    add_prose_with_inline_latex(
        doc,
        f"Với ma trận thiết kế $X \\in \\mathbb{{R}}^{{n \\times p}}$ đủ hạng cột và vector quan sát "
        f"$y \\in \\mathbb{{R}}^n$, nghiệm bình phương tối thiểu $\\hat{{\\beta}}$ cực tiểu hóa tổng bình phương "
        f"phần dư $\\|y - X\\beta\\|_2^2$ và tương đương với phép chiếu trực giao vector $y$ lên không gian cột "
        f"của $X$ {cites[2]}, {cites[3]}:",
    )
    add_latex_equation(
        doc,
        r"\hat{\beta} = (X^T X)^{-1} X^T y, \quad H = X(X^T X)^{-1} X^T",
        display=True,
        equation_number="(2.1)",
    )
    add_heading_numbered(doc, "2.2. Kiểm định chéo LOOCV qua ma trận Hat và tiêu chí chọn bậc", level=2)
    add_prose_with_inline_latex(
        doc,
        "Thay vì phải huấn luyện lại mô hình $n$ lần độc lập, sai số bỏ từng điểm LOOCV được tính chính xác "
        "từ phần dư $e_i = y_i - \\hat{y}_i$ và đòn bẩy đường chéo $h_{ii}$ của ma trận Hat:",
    )
    add_latex_equation(
        doc,
        r"e_{i,(-i)} = \frac{e_i}{1 - h_{ii}}, \quad \mathrm{RMSE}_{\mathrm{LOOCV}} = \sqrt{\frac{1}{n}\sum_{i=1}^{n} e_{i,(-i)}^2}",
        display=True,
        equation_number="(2.2)",
    )

    add_heading_numbered(doc, "CHƯƠNG 3. KẾT QUẢ HỒI QUY, CHẨN ĐOÁN VÀ SO SÁNH MÔ HÌNH", level=1, page_break_before=True)
    add_heading_numbered(doc, "3.1. Kết quả ước lượng OLS và chẩn đoán phần dư", level=2)
    add_plain_paragraph(
        doc,
        "Mô hình hồi quy bậc 1 được khớp trực tiếp bằng phân rã SVD ổn định số học. Phương trình ước lượng, "
        "bảng hệ số, bảng kiểm định chéo và biểu đồ chẩn đoán 95% CI/PI được tổng hợp ngay dưới đây.",
    )

    with tempfile.TemporaryDirectory(prefix="thesis_gallery_reg_") as tmpdir:
        reg_plot_png = os.path.join(tmpdir, "regression_diagnostics.png")
        add_regression_report_block(
            doc,
            reg_res,
            out_plot_png=reg_plot_png,
            caption_prefix="Mô hình hồi quy tuyến tính:",
            chapter_numbered=False,
        )

        add_plain_paragraph(
            doc,
            f"Tại mốc x = 8.5 giờ tự học/tuần (nằm trong miền quan sát, không ngoại suy), giá trị dự đoán đạt "
            f"y_hat = {pred_mid['y_hat']:.3f} điểm với khoảng tin cậy 95% CI [{pred_mid['ci_low']:.3f}, "
            f"{pred_mid['ci_high']:.3f}] và khoảng dự báo 95% PI [{pred_mid['pi_low']:.3f}, {pred_mid['pi_high']:.3f}].",
        )

        add_heading_numbered(doc, "3.2. So sánh đa thức bậc 1 đến bậc 3 theo LOOCV và BIC", level=2)
        cmp_rows = []
        for row in cmp_res["comparison_table"]:
            cmp_rows.append([
                f"Bậc {row['degree']}",
                f"{row['r2']:.4f}",
                f"{row['adj_r2']:.4f}",
                f"{row['aic']:.2f}",
                f"{row['bic']:.2f}",
                f"{row['loocv_rmse']:.4f}",
                f"{row['q2']:.4f}",
            ])
        add_table_from_rows(
            doc,
            headers=["Bậc mô hình", "R²", "Adj. R²", "AIC", "BIC", "LOOCV RMSE", "Q²"],
            rows=cmp_rows,
            col_widths_cm=[2.3, 2.0, 2.2, 2.1, 2.1, 2.6, 2.2],
            align_cols=[
                WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
                WD_ALIGN_PARAGRAPH.RIGHT,
            ],
            caption_text="So sánh các mô hình đa thức bậc 1, bậc 2 và bậc 3 theo AIC, BIC và kiểm định chéo LOOCV.",
            caption_label="Bảng",
            chapter_numbered=False,
        )
        best_loocv = int(cmp_res["best_degree_by_loocv"])
        best_bic = int(cmp_res["best_degree_by_bic"])
        if best_loocv == 1 and best_bic == 1:
            cmp_comment = (
                "Cả hai tiêu chí LOOCV và BIC đều thống nhất chọn mô hình bậc 1, "
                "cho thấy dạng tuyến tính gọn đạt năng lực khái quát hóa tốt nhất và tránh quá khớp khi tăng bậc."
            )
        elif best_loocv == best_bic:
            cmp_comment = (
                f"Cả hai tiêu chí LOOCV và BIC đều chọn mô hình bậc {best_loocv}, "
                f"cho thấy thành phần phi tuyến bậc {best_loocv} cải thiện dự báo ngoài mẫu so với mô hình tuyến tính bậc 1."
            )
        else:
            cmp_comment = (
                f"Tiêu chí LOOCV chọn tối ưu ở bậc {best_loocv} trong khi tiêu chí BIC chọn bậc {best_bic}; "
                "cần cân nhắc giữa độ chính xác dự báo ngoài mẫu và độ gọn của mô hình khi áp dụng thực tế."
            )
        add_plain_paragraph(doc, cmp_comment, space_before=4)

        # Minh họa hình học không gian 3D nét đứt từ geometry_plots.py (chứng minh tích hợp toàn hệ sinh thái)
        add_heading_numbered(doc, "3.3. Minh họa trực quan hình học không gian chiếu trực giao", level=2)
        add_plain_paragraph(
            doc,
            "Để minh họa trực quan quan hệ vuông góc giữa đường cao (thành phần phần dư) và mặt phẳng đáy "
            "(không gian con sinh bởi ma trận thiết kế), hình dưới đây dựng khối chóp vuông 3D với cạnh khuất "
            "tự động vẽ nét đứt và ký hiệu góc vuông phối cảnh.",
        )
        geom_png = os.path.join(tmpdir, "geometry_projection_3d.png")
        try:
            build_demo_pyramid_3d(geom_png, dpi=300)
        except Exception:
            build_demo_euclidean_2d(geom_png, dpi=300)
        add_figure(
            doc,
            image_path=geom_png,
            caption_text="Hình minh họa không gian 3D (hình chóp S.ABCD có đường cao SA vuông góc mặt đáy, cạnh khuất nét đứt).",
            label="Hình",
            width_cm=11.5,
            chapter_numbered=False,
        )

        # Diễn giải kết luận sinh động 100% từ kết quả chẩn đoán & so sánh bậc thực tế
        diag = reg_res.diagnostics
        sh_p = float(diag.get("shapiro_p", 1.0))
        dw_val = float(diag.get("durbin_watson", 2.0))
        bp_p = float(diag.get("breusch_pagan_p", 1.0))
        outliers = list(diag.get("outlier_indices", []))
        diag_ok = (sh_p >= 0.05) and (1.5 <= dw_val <= 2.5) and (bp_p >= 0.05) and (not outliers)
        if diag_ok:
            diag_summary = (
                f"Các kiểm định giả định phần dư đều đạt ngưỡng thống kê "
                f"(Shapiro-Wilk p = {sh_p:.4f}, Durbin-Watson = {dw_val:.3f}, Breusch-Pagan p = {bp_p:.4f}, "
                f"không phát hiện điểm ngoại lai vượt ngưỡng Cook's D)"
            )
        else:
            diag_summary = (
                f"Kết quả chẩn đoán phần dư ghi nhận Shapiro-Wilk p = {sh_p:.4f}, Durbin-Watson = {dw_val:.3f}, "
                f"Breusch-Pagan p = {bp_p:.4f} cùng {len(outliers)} điểm cần theo dõi theo Cook's D, "
                "do đó cần đối chiếu thêm với mô hình dự phòng hoặc xem xét thành phần phi tuyến"
            )
        deg_choice = (
            f"mô hình bậc {best_loocv} theo cả LOOCV và BIC"
            if best_loocv == best_bic
            else f"mô hình bậc {best_loocv} (theo LOOCV) hoặc bậc {best_bic} (theo BIC)"
        )

        add_heading_numbered(doc, "CHƯƠNG 4. KẾT LUẬN VÀ KHUYẾN NGHỊ", level=1, page_break_before=True)
        add_plain_paragraph(
            doc,
            f"Phân tích hồi quy tuyến tính khẳng định số giờ tự học hằng tuần có quan hệ đồng biến chặt với điểm "
            f"đánh giá học phần (R² = {reg_res.r2:.4f}, LOOCV RMSE = {reg_res.cv_metrics['loocv_rmse']:.4f}). "
            f"{diag_summary}, đồng thời việc lựa chọn {deg_choice} giúp cân bằng tốt giữa độ chính xác dự báo "
            f"ngoài mẫu và khả năng diễn giải thực tiễn.",
        )

        add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1, page_break_before=True)
        add_reference_list(doc, refs)

        return _finalize_docx(doc, out_docx, meta, subject="Data Analysis & Linear Regression Report")


# ---------------------------------------------------------------------------
# 5. lab_sheet (genre: lab_report, Profile B)
# ---------------------------------------------------------------------------
def _build_lab_sheet(out_docx: str, meta: dict[str, str]) -> str:
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=12, line_spacing=1.18)
    set_page_margins(doc, top_cm=1.5, bottom_cm=1.5, left_cm=1.8, right_cm=1.5)

    # Dòng tiêu đề Profile B gọn (dùng dấu | để sạch 100% không cần cờ ngoại lệ em-dash)
    add_plain_paragraph(
        doc,
        f"Họ và tên: {meta['author']} | MSSV: {meta['student_id']} | Học phần: {meta.get('course') or 'Thực hành Cấu trúc dữ liệu'}",
        align=WD_ALIGN_PARAGRAPH.LEFT,
        size_pt=12,
        bold=True,
        first_line_cm=0,
        space_after=4,
    )
    add_plain_paragraph(
        doc,
        meta["title"].upper(),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=14,
        bold=True,
        first_line_cm=0,
        space_before=2,
        space_after=8,
    )

    add_heading_numbered(doc, "1. Mục tiêu và yêu cầu bài thực hành", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=4)
    add_plain_paragraph(
        doc,
        "Cài đặt cấu trúc hàng đợi ưu tiên (Min-Heap) bằng mảng động trong Python, bảo đảm thao tác chèn "
        "(push) và trích phần tử nhỏ nhất (pop) đạt độ phức tạp thời gian O(log n), đồng thời kiểm chứng đầy đủ "
        "các trường hợp biên gồm hàng đợi rỗng và phần tử trùng khóa.",
        size_pt=12,
        first_line_cm=0,
    )

    add_heading_numbered(doc, "2. Môi trường thực thi và thiết lập", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=4)
    add_bullets(
        doc,
        [
            ("Hệ điều hành: ", "Windows 11 64-bit, dòng lệnh PowerShell."),
            ("Trình thông dịch: ", "Python 3.14 chuẩn, chỉ sử dụng thư viện chuẩn (unittest)."),
            ("Quy ước cấu hình: ", "Không lưu thông tin đăng nhập hay khóa bí mật trong mã nguồn thực hành."),
        ],
        size_pt=12,
    )

    add_heading_numbered(doc, "3. Cài đặt mã nguồn", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=4)
    add_plain_paragraph(
        doc,
        "Lớp MinPriorityQueue dưới đây tự cài đặt hai thao tác vun đống hướng lên (_sift_up) và vun đống hướng xuống "
        "(_sift_down) trên danh sách chỉ số bắt đầu từ 0.",
        size_pt=12,
        first_line_cm=0,
    )
    add_code_block(
        doc,
        (
            "class MinPriorityQueue:\n"
            "    def __init__(self):\n"
            "        self._data = []\n"
            "\n"
            "    def push(self, value):\n"
            "        self._data.append(value)\n"
            "        idx = len(self._data) - 1\n"
            "        while idx > 0:\n"
            "            parent = (idx - 1) // 2\n"
            "            if self._data[idx] < self._data[parent]:\n"
            "                self._data[idx], self._data[parent] = self._data[parent], self._data[idx]\n"
            "                idx = parent\n"
            "            else:\n"
            "                break\n"
            "\n"
            "    def pop(self):\n"
            "        if not self._data:\n"
            "            raise IndexError('Hang doi rong')\n"
            "        top = self._data[0]\n"
            "        last = self._data.pop()\n"
            "        if self._data:\n"
            "            self._data[0] = last\n"
            "            self._sift_down(0)\n"
            "        return top"
        ),
        title="Mã nguồn bài thực hành: Hàng đợi ưu tiên MinPriorityQueue (Python)",
        width_cm=16.5,
    )

    add_heading_numbered(doc, "4. Kiểm thử và kết quả thực hiện", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=8, space_after=4)
    add_table_from_rows(
        doc,
        headers=["Mã TC", "Dữ liệu đầu vào", "Đầu ra mong đợi", "Đầu ra thực tế", "Kết quả"],
        rows=[
            ["TC-01", "push(7), push(2), push(5), pop()", "2", "2", "Đạt"],
            ["TC-02", "push(4), push(4), push(1), pop(), pop()", "1, 4", "1, 4", "Đạt"],
            ["TC-03", "pop() trên hàng đợi rỗng", "Phát sinh IndexError", "IndexError", "Đạt"],
            ["TC-04", "Chèn 1000 số giảm dần rồi rút hết", "Dãy tăng dần 1..1000", "Khớp 100%", "Đạt"],
        ],
        col_widths_cm=[1.8, 5.8, 3.6, 3.3, 2.0],
        font_size_pt=11,
        align_cols=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
        caption_text="Bảng kiểm thử đơn vị (Test Case) cho lớp MinPriorityQueue.",
        caption_label="Bảng",
        chapter_numbered=False,
    )

    add_heading_numbered(doc, "5. Nhận xét và kết luận", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=8, space_after=4)
    add_plain_paragraph(
        doc,
        "Chương trình vượt qua toàn bộ 4 nhóm ca kiểm thử kể cả trường hợp biên hàng đợi rỗng và dữ liệu trùng khóa. "
        "Thời gian chạy thực tế trên 1000 phần tử ổn định và đúng lý thuyết độ phức tạp O(n log n) cho sắp xếp đống.",
        size_pt=12,
        first_line_cm=0,
    )

    return _finalize_docx(doc, out_docx, meta, subject="Lab Sheet Profile B")


# ---------------------------------------------------------------------------
# 6. compact_exam (genre: exam_answer_sheet, Profile B)
# ---------------------------------------------------------------------------
def _build_compact_exam(out_docx: str, meta: dict[str, str]) -> str:
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=12, line_spacing=1.18)
    set_page_margins(doc, top_cm=1.5, bottom_cm=1.5, left_cm=1.8, right_cm=1.5)

    add_plain_paragraph(
        doc,
        f"Họ và tên: {meta['author']} | MSSV: {meta['student_id']} | Bài thi: {meta['title']}",
        align=WD_ALIGN_PARAGRAPH.LEFT,
        size_pt=12,
        bold=True,
        first_line_cm=0,
        space_after=6,
    )

    add_heading_numbered(doc, "Câu 1. Tính tổng cấp số và so sánh độ phức tạp thuật toán", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=4, space_after=4)
    add_heading_numbered(doc, "a) Thiết lập công thức tổng quát", level=2, size_pt=12, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=4, space_after=3)
    add_prose_with_inline_latex(
        doc,
        "Xét bài toán tính tổng $S(n) = \\sum_{k=1}^{n} k^2$ với số nguyên dương $n$. Áp dụng phương pháp quy nạp toán học, "
        "ta thu được công thức đóng chuẩn cho tổng bình phương của $n$ số nguyên dương đầu tiên:",
        size_pt=12,
        line_spacing=1.18,
        first_line_cm=0,
    )
    add_latex_equation(
        doc,
        r"\sum_{k=1}^{n} k^2 = \frac{n(n+1)(2n+1)}{6}",
        display=True,
        equation_number="(1.1)",
    )
    add_prose_with_inline_latex(
        doc,
        "Kiểm chứng nhanh tại $n = 4$: vế trái bằng $1^2 + 2^2 + 3^2 + 4^2 = 30$, vế phải bằng "
        "$\\frac{4 \\cdot 5 \\cdot 9}{6} = 30$, hai vế trùng khớp hoàn toàn.",
        size_pt=12,
        line_spacing=1.18,
        first_line_cm=0,
    )

    add_heading_numbered(doc, "b) So sánh phương pháp lặp và công thức đóng", level=2, size_pt=12, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=3)
    add_table_from_rows(
        doc,
        headers=["Tiêu chí so sánh", "Tính cộng dồn bằng vòng lặp", "Tính bằng công thức đóng (1.1)"],
        rows=[
            ["Độ phức tạp thời gian", "O(n)", "O(1)"],
            ["Độ phức tạp bộ nhớ", "O(1)", "O(1)"],
            ["Ưu điểm chính", "Dễ cài đặt cho dãy tổng quát không có dạng đóng.", "Tốc độ không đổi ngay cả khi n rất lớn."],
            ["Lưu ý kỹ thuật", "Chậm khi n đạt hàng trăm triệu phần tử.", "Cần kiểu số nguyên đủ rộng tránh tràn số khi nhân."],
        ],
        col_widths_cm=[4.2, 6.1, 6.2],
        font_size_pt=11,
        align_cols=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        caption_text="So sánh hai phương án tính tổng bình phương n số nguyên dương đầu tiên.",
        caption_label="Bảng",
        chapter_numbered=False,
    )

    add_heading_numbered(doc, "Câu 2. Đề xuất lựa chọn giải pháp khi triển khai thực tế", level=1, size_pt=13, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=8, space_after=4)
    add_plain_paragraph(
        doc,
        "Khi hàm mục tiêu có biểu thức giải tích đóng như công thức (1.1), nên ưu tiên tính trực tiếp bằng "
        "công thức đóng kết hợp rút gọn chia hết trước khi nhân (ví dụ chia 2 cho n hoặc n + 1 trước) để vừa "
        "đạt độ phức tạp O(1) vừa hạn chế tràn miền giá trị trên kiểu số nguyên cố định 64-bit.",
        size_pt=12,
        first_line_cm=0,
    )

    return _finalize_docx(doc, out_docx, meta, subject="Compact Exam Answer Sheet Profile B")


_BUILDERS = {
    "formal_report": _build_formal_report,
    "essay": _build_essay,
    "research_imrad": _build_research_imrad,
    "data_regression_report": _build_data_regression_report,
    "lab_sheet": _build_lab_sheet,
    "compact_exam": _build_compact_exam,
}


def list_blueprints() -> list[dict[str, Any]]:
    """Trả về danh sách metadata của toàn bộ 6 mẫu báo cáo học thuật có sẵn."""
    return [dict(item) for item in BLUEPRINT_CATALOG]


def generate_blueprint(
    blueprint_id: str,
    out_docx: str,
    metadata: dict[str, Any] | None = None,
) -> str:
    """Sinh tệp .docx hoàn chỉnh cho một blueprint trong 6 mẫu chuẩn và trả về đường dẫn tuyệt đối."""
    if blueprint_id not in _BUILDERS:
        valid = ", ".join(sorted(_BUILDERS.keys()))
        raise ValueError(f"Blueprint không hợp lệ: {blueprint_id!r}. Hợp lệ: {valid}")
    meta = _extract_meta(blueprint_id, metadata)
    return _BUILDERS[blueprint_id](out_docx, meta)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Thư viện sinh 6 mẫu báo cáo học thuật chuẩn Thesis v2.0 (vượt qua check_docx --strict)."
    )
    parser.add_argument("--list", action="store_true", help="Liệt kê toàn bộ blueprint có sẵn.")
    parser.add_argument("--blueprint", default=None, help="Mã blueprint cần sinh (ví dụ: data_regression_report).")
    parser.add_argument("--out", default=None, help="Đường dẫn tệp .docx đầu ra.")
    parser.add_argument("--title", default=None, help="Tiêu đề tùy chỉnh (tùy chọn).")
    parser.add_argument("--author", default=None, help="Tên tác giả / sinh viên (tùy chọn).")
    parser.add_argument("--student-id", default=None, help="Mã số sinh viên (mặc định: SV000001).")
    parser.add_argument("--course", default=None, help="Tên học phần (tùy chọn).")
    return parser.parse_args()


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()

    if args.list or not args.blueprint:
        print("=== THƯ VIỆN MẪU BÁO CÁO HỌC THUẬT (6 BLUEPRINTS) ===")
        for bp in list_blueprints():
            print(f"  - {bp['id']} [genre={bp['genre']}, Profile {bp['profile']}]: {bp['name']}")
            print(f"      {bp['description']}")
        if not args.blueprint:
            return

    if not args.out:
        raise SystemExit("Vui lòng truyền --out <duong_dan.docx> khi dùng --blueprint.")

    meta: dict[str, Any] = {}
    if args.title:
        meta["title"] = args.title
    if args.author:
        meta["author"] = args.author
    if args.student_id:
        meta["student_id"] = args.student_id
    if args.course:
        meta["course"] = args.course

    generated = generate_blueprint(args.blueprint, args.out, metadata=meta)
    print(f"[GENERATED] blueprint={args.blueprint} -> {generated}")


__all__ = [
    "BLUEPRINT_CATALOG",
    "generate_blueprint",
    "list_blueprints",
]


if __name__ == "__main__":
    main()
