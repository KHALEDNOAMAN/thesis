"""
Công cụ kiểm tra chất lượng tệp .docx trước khi xuất PDF (Pre-flight DOCX Auditor v2.0).

12 nhóm kiểm tra tự động:
 1. eastAsia_and_cjk_fonts: Run văn bản thiếu w:eastAsia hoặc chứa font CJK fallback.
 2. em_en_dash: Dấu gạch ngang dài em-dash (—) và en-dash (–) xuất hiện trong văn xuôi.
 3. ai_cliches: Sáo ngữ AI tiếng Việt & tiếng Anh (từ references/style_de_ai.md) và nhãn lặp.
 4. heading_hierarchy: Heading bị nhảy cóc cấp (ví dụ Heading 1 nhảy thẳng sang Heading 3).
 5. static_captions: Chú thích Hình/Bảng (Caption) gõ tĩnh không có trường động SEQ/STYLEREF.
 6. tables_missing_tblHeader: Bảng dữ liệu có viền (>=2 hàng, >=2 cột) thiếu <w:tblHeader/>.
 7. consecutive_empty_paras: Từ 2 đoạn trống liên tiếp trở lên (tạo khoảng hở bằng Enter).
 8. placeholders: Chuỗi placeholder sót từ template mẫu hoặc lỗi trường Word.
 9. citation_bijection: Đối chiếu song ánh trích dẫn thân bài (APA/IEEE) với Tài liệu tham khảo.
10. caption_placement: Vị trí Caption Bảng (ngay trước bảng, keep_with_next) và Hình (ngay sau ảnh/khung, đoạn trước có keep_with_next).
11. typography_and_orphans: Heading mồ côi và toán tử lập trình thô (!=, >=, <=, ->) lọt trong văn xuôi.
12. genre_mandatory_gate: Cổng luật bắt buộc theo thể loại (--genre) đọc từ mandatory_rules.toml.
"""
import argparse
import pathlib
import re
import sys
import tomllib
import zipfile
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"

CJK_FONTS = (
    "Yu Gothic",
    "YuGothic",
    "Yu Mincho",
    "MS Gothic",
    "MS Mincho",
    "MS PGothic",
    "MS PMincho",
    "ＭＳ ゴシック",
    "ＭＳ 明朝",
)
CJK_RE = re.compile("|".join(re.escape(f) for f in CJK_FONTS), re.IGNORECASE)

MONOSPACE_FONTS = (
    "consolas",
    "courier new",
    "courier",
    "dejavu sans mono",
    "fira code",
    "jetbrains mono",
    "lucida console",
    "cascadia mono",
    "cascadia code",
)

DEFAULT_CLICHES = [
    "đóng vai trò then chốt",
    "không thể phủ nhận",
    "có thể thấy rõ ràng rằng",
    "từ đó ta có thể dễ dàng nhận thấy",
    "một cách toàn diện",
    "một cách chi tiết và chặt chẽ",
    "tổng kết lại",
    "đáng chú ý là",
    "cần lưu ý rằng",
    "vô cùng quan trọng",
    "mang tính nền tảng",
    "delve",
    "delves",
    "tapestry",
    "furthermore",
    "moreover",
    "notably",
    "crucially",
    "it is worth noting",
    "it is important to note",
    "in conclusion",
    "comprehensive",
    "meticulously",
    "seamlessly",
    "plays a pivotal role",
    "paramount",
    "underscores",
    "leveraging",
    "pivotal",
    "nuanced",
    "multifaceted",
    "intricate",
]

ROBOTIC_WRAPPER_RE = re.compile(r"(kiến thức nền\s*\(|background knowledge\s*\()", re.IGNORECASE)

PLACEHOLDER_TOKENS = [
    "TÊN ĐỀ TÀI",
    "Họ và tên sinh viên",
    "STUDENT NAME",
    "STUDENT ID",
    "PLACEHOLDER",
    "Lorem ipsum",
    "Error!",
    "Bookmark not defined",
    "No table of figures",
    "MSc.",
    "TODO",
    "TBD",
    "[ Chèn ảnh",
    "[Chèn ảnh",
]

CAPTION_PREFIX_RE = re.compile(r"^(Hình|Bảng|Figure|Table)\s+\d+(?:\.\d+)?\s*:", re.IGNORECASE)
TABLE_CAPTION_RE = re.compile(r"^(Bảng|Table)\b", re.IGNORECASE)
FIGURE_CAPTION_RE = re.compile(r"^(Hình|Figure)\b", re.IGNORECASE)
HEADING_STYLE_RE = re.compile(r"^Heading\s*([1-9])$", re.IGNORECASE)

REF_HEADING_RE = re.compile(
    r"^(?:(?:chương|chapter)\s+\d+[\.\s]*)?(?:\d+[\.\s]+)?(?:danh\s+mục\s+)?"
    r"(?:tài\s+liệu\s+tham\s+khảo|references|bibliography)\s*$",
    re.IGNORECASE,
)

# Toán tử lập trình thô không nên lọt vào văn xuôi thường (nên viết bằng ký hiệu toán học hoặc OMML)
RAW_CODE_OP_RE = re.compile(r"(?:!=|>=|<=|->)")

# Trích dẫn IEEE: [1], [1, 2], [1]-[3], [1-3]
IEEE_NON_CITATION_BRACKET_RE = re.compile(
    r"(?:(?:\b(?:chỉ\s+số|vị\s+trí|khoảng|đoạn|miền|mảng|danh\s+sách|tập|hàng|cột|"
    r"index|indices|interval|range|array|list|domain|slice|ci|pi)\s*)|[=∈⊂⊆]\s*)"
    r"\[\s*\d+(?:\s*,\s*\d+)*\s*\]",
    re.IGNORECASE,
)
IEEE_RANGE_BRACKET_RE = re.compile(r"(?<![A-Za-z0-9_])\[(\d{1,3})\]\s*[-–—]\s*\[(\d{1,3})\]")
IEEE_RANGE_INNER_RE = re.compile(r"(?<![A-Za-z0-9_])\[(\d{1,3})\s*[-–—]\s*(\d{1,3})\]")
IEEE_SINGLE_LIST_RE = re.compile(r"(?<![A-Za-z0-9_])\[(\d{1,3}(?:\s*,\s*\d{1,3})*)\]")
IEEE_REF_ENTRY_RE = re.compile(r"^\s*\[(\d{1,3})\]")

# Trích dẫn APA: (Tác giả, 2021) và Tác giả (2021)
PAREN_BLOCK_RE = re.compile(r"\(([^()]{4,180})\)")
APA_PAREN_CHUNK_RE = re.compile(
    r"^\s*(?:(?:xem(?:\s+thêm)?|see(?:\s+also)?|e\.g\.,?|cf\.?)\s+)?"
    r"([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\.\-\&\s]{1,75}?)\s*,\s*((?:19|20)\d{2}[a-z]?)"
    r"(?:\s*,\s*(?:p\.|pp\.|tr\.|trang|ch\.|chap\.)\s*[\d\-–]+)?\s*$"
)
APA_NARRATIVE_RE = re.compile(
    r"(?<![A-Za-zÀ-ỹ0-9_])"
    r"([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]{1,28}"
    r"(?:\s+(?:&|và|and)\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-]{1,28}|\s+et\s+al\.?|\s+và\s+cộng\s+sự)?)"
    r"\s*\(((?:19|20)\d{2}[a-z]?)\)"
)

NON_AUTHOR_WORDS = {
    "năm", "tháng", "quý", "ngày", "tuần", "giai", "đoạn", "học", "kỳ", "đợt", "khóa",
    "chương", "chapter", "bảng", "table", "hình", "figure", "mục", "phần", "section",
    "tập", "số", "lần", "câu", "bài", "mẫu", "nhóm", "lớp", "phiên", "bản", "version",
    "release", "hà", "nội", "tp", "tphcm", "việt", "nam", "python", "word", "windows",
    "linux", "java", "sql", "html", "css", "một", "hai", "ba", "từ", "đến", "theo",
    "trong", "tại", "khi", "vào", "sau", "trước", "giữa", "bởi", "như", "gồm", "gọi",
    "xem", "bước", "quyển", "đề", "với", "cho", "của", "các", "những", "này", "đó",
    "tổng", "số liệu", "dữ liệu", "kết quả", "thống kê", "báo cáo", "tiểu luận", "đồ án",
}

AUTHOR_STOP_TOKENS = {"et", "al", "và", "and", "cộng", "sự", "của", "the", "of", "in", "for", "de", "van", "von"}

CORE_NDA_SECRET_PATTERNS = [
    "API_KEY",
    "SECRET_KEY",
    "BEGIN RSA PRIVATE KEY",
    "password=",
    "Bearer ",
]

# Bộ luật fallback tối thiểu khi chưa tìm thấy references/mandatory_rules.toml
DEFAULT_MANDATORY_RULES: dict = {
    "global_invariants": {
        "table_caption_position": "above",
        "figure_caption_position": "below",
        "nda_secret_patterns": list(CORE_NDA_SECRET_PATTERNS),
    },
    "genres": {
        "thesis_capstone": {
            "display_name": "Khóa luận / Luận văn tốt nghiệp",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["mở đầu", "giới thiệu", "introduction"],
                ["cơ sở lý thuyết", "tổng quan", "literature"],
                ["phương pháp", "thiết kế", "method"],
                ["kết quả", "thực nghiệm", "result"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 5,
            "require_toc": True,
            "special_checks": [],
        },
        "essay_political_social": {
            "display_name": "Tiểu luận lý luận & xã hội",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["mở đầu", "đặt vấn đề", "introduction"],
                ["cơ sở lý luận", "lý luận", "khái niệm", "chương 1"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 2,
            "require_toc": True,
            "special_checks": [],
        },
        "case_study_econ_biz": {
            "display_name": "Báo cáo Case Study Kinh tế / Quản trị",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["bối cảnh", "tổng quan", "mở đầu", "background"],
                ["phân tích", "thực trạng", "analysis"],
                ["giải pháp", "khuyến nghị", "recommendation"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 2,
            "require_toc": False,
            "special_checks": [],
        },
        "research_imrad": {
            "display_name": "Báo cáo nghiên cứu khoa học (IMRaD)",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["tóm tắt", "abstract"],
                ["mở đầu", "giới thiệu", "introduction"],
                ["phương pháp", "method"],
                ["kết quả", "thảo luận", "result", "discussion"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 2,
            "require_toc": False,
            "special_checks": ["apa_jars_stats"],
        },
        "literature_review": {
            "display_name": "Tổng quan tài liệu hệ thống",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["mở đầu", "giới thiệu", "introduction"],
                ["phương pháp", "tìm kiếm", "prisma", "method"],
                ["tổng hợp", "kết quả", "thảo luận", "synthesis"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 5,
            "require_toc": True,
            "special_checks": [],
        },
        "data_regression_report": {
            "display_name": "Báo cáo phân tích dữ liệu & hồi quy",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["mở đầu", "giới thiệu", "bài toán", "introduction"],
                ["dữ liệu", "phương pháp", "mô hình", "method"],
                ["kết quả", "hồi quy", "chẩn đoán", "kiểm định", "result"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 2,
            "require_toc": True,
            "special_checks": ["apa_jars_stats"],
        },
        "software_project": {
            "display_name": "Báo cáo đồ án phần mềm / Web / CSDL",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["mở đầu", "giới thiệu", "introduction"],
                ["cơ sở lý thuyết", "công nghệ", "theory"],
                ["phân tích", "thiết kế", "architecture", "design"],
                ["cài đặt", "kiểm thử", "implementation", "testing"],
                ["kết luận", "conclusion"],
                ["tài liệu tham khảo", "references"],
            ],
            "min_references": 2,
            "require_toc": True,
            "special_checks": ["nda_secret_scan"],
        },
        "lab_report": {
            "display_name": "Báo cáo thực hành / Phiếu Lab",
            "recommended_profile": "B",
            "required_heading_groups": [
                ["mục tiêu", "yêu cầu", "objective"],
                ["môi trường", "cấu hình", "cài đặt", "mã nguồn", "thực hiện", "environment"],
                ["kiểm thử", "kết quả", "test", "nhận xét"],
            ],
            "min_references": 0,
            "require_toc": False,
            "special_checks": ["nda_secret_scan"],
        },
        "math_stem_solutions": {
            "display_name": "Bài giải Toán / STEM",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["lời giải", "bài", "solution", "chương"],
            ],
            "min_references": 0,
            "require_toc": False,
            "special_checks": [],
        },
        "network_exam": {
            "display_name": "Bài thi & Lab Mạng máy tính",
            "recommended_profile": "B",
            "required_heading_groups": [
                ["câu", "bài", "phần", "question", "task"],
            ],
            "min_references": 0,
            "require_toc": False,
            "special_checks": [],
        },
        "internship_report": {
            "display_name": "Báo cáo thực tập doanh nghiệp",
            "recommended_profile": "A",
            "required_heading_groups": [
                ["giới thiệu", "đơn vị", "tổng quan", "mở đầu"],
                ["nội dung thực tập", "công việc", "kết quả"],
                ["kết luận", "nhận xét"],
            ],
            "min_references": 1,
            "require_toc": True,
            "special_checks": ["nda_secret_scan"],
        },
        "presentation_handout": {
            "display_name": "Tài liệu phát tay đi kèm slide",
            "recommended_profile": "B",
            "required_heading_groups": [
                ["tóm tắt", "nội dung", "mục tiêu", "tổng quan"],
            ],
            "min_references": 0,
            "require_toc": False,
            "special_checks": [],
        },
        "exam_answer_sheet": {
            "display_name": "Phiếu trả lời bài thi tự luận",
            "recommended_profile": "B",
            "required_heading_groups": [
                ["câu\\s*1", "bài\\s*1", "question\\s*1"],
            ],
            "min_references": 0,
            "require_toc": False,
            "special_checks": [],
        },
    },
}


def load_cliches_from_style_doc(style_doc_path: pathlib.Path) -> list[str]:
    """Đọc danh sách cụm từ sáo ngữ AI bọc trong dấu backtick tại mục 3 của style_de_ai.md."""
    if not style_doc_path.is_file():
        return list(DEFAULT_CLICHES)

    text = style_doc_path.read_text(encoding="utf-8")
    sec_match = re.search(r"##\s*3\.\s*Danh sách cấm sáo ngữ AI.*?(?=\n##\s*4\.|\Z)", text, re.S)
    if not sec_match:
        return list(DEFAULT_CLICHES)

    raw_phrases = re.findall(r"`([^`]+)`", sec_match.group(0))
    stop_connectors = {"hơn thế nữa,", "bên cạnh đó,", "ngoài ra,", "do đó,", "nhìn chung", "tối ưu hóa"}
    cliches = []
    for ph in raw_phrases:
        cleaned = ph.strip()
        if len(cleaned) >= 4 and cleaned.lower() not in stop_connectors:
            if cleaned.lower() not in [c.lower() for c in cliches]:
                cliches.append(cleaned)
    return cliches or list(DEFAULT_CLICHES)


def load_mandatory_rules(rules_path: pathlib.Path | None = None) -> dict:
    """Nạp bộ quy tắc bắt buộc từ mandatory_rules.toml (có fallback tối thiểu nếu tệp chưa tồn tại)."""
    default_path = pathlib.Path(__file__).resolve().parent.parent / "references" / "mandatory_rules.toml"
    target = rules_path if rules_path is not None else default_path
    if target.is_file():
        try:
            loaded = tomllib.loads(target.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and "genres" in loaded:
                return loaded
        except Exception:
            pass
    return DEFAULT_MANDATORY_RULES


def _para_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.findall(f".//{W}t"))


def _para_all_text_with_math(p_el) -> str:
    """Trích toàn bộ chữ từ cả <w:t> lẫn công thức OMML <m:t> để kiểm tra chỉ số thống kê / bí mật."""
    parts = []
    for node in p_el.iter():
        if node.tag in (f"{W}t", f"{M}t") and node.text:
            parts.append(node.text)
    return "".join(parts)


def _run_font_lower(r_el) -> str:
    rPr = r_el.find(f"{W}rPr")
    if rPr is None:
        return ""
    rFonts = rPr.find(f"{W}rFonts")
    if rFonts is None:
        return ""
    for attr in ("ascii", "hAnsi", "cs"):
        val = rFonts.get(f"{W}{attr}")
        if val:
            return val.strip().lower()
    return ""


def _is_monospace_run(r_el) -> bool:
    font = _run_font_lower(r_el)
    return any(mf in font for mf in MONOSPACE_FONTS)


def _para_prose_text(p_el) -> str:
    """Trích văn bản văn xuôi thường, bỏ qua run monospace (Consolas/Courier) và OMML."""
    chunks = []
    for r in p_el.findall(f".//{W}r"):
        # Bỏ qua run nằm bên trong OMML (chỉ giữ run văn bản ngoài công thức)
        parent = r.getparent()
        inside_math = False
        while parent is not None and parent is not p_el:
            if parent.tag.startswith(M):
                inside_math = True
                break
            parent = parent.getparent()
        if inside_math or _is_monospace_run(r):
            continue
        for t in r.findall(f"{W}t"):
            if t.text:
                chunks.append(t.text)
    return "".join(chunks)


def _is_code_table(tbl_el) -> bool:
    """Nhận diện bảng khung mã nguồn Consolas (ví dụ tạo bởi docx_helpers.add_code_block)."""
    runs = [r for r in tbl_el.findall(f".//{W}r") if "".join(t.text or "" for t in r.findall(f"{W}t")).strip()]
    if not runs:
        return False
    mono_runs = sum(1 for r in runs if _is_monospace_run(r))
    # Bảng code có tiêu đề có 1 run Times New Roman + nhiều run Consolas nên tỷ lệ >= 50% là đủ nhận diện
    rows = tbl_el.findall(f"{W}tr")
    ncols = len(rows[0].findall(f"{W}tc")) if rows else 0
    return ncols == 1 and mono_runs > 0 and (mono_runs / len(runs)) >= 0.4


def _para_style(p_el) -> str:
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        return ""
    pStyle = pPr.find(f"{W}pStyle")
    return pStyle.get(f"{W}val", "") if pStyle is not None else ""


def _has_keep_with_next(p_el) -> bool:
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        return False
    kn = pPr.find(f"{W}keepNext")
    if kn is None:
        return False
    val = (kn.get(f"{W}val") or "1").strip().lower()
    return val not in ("0", "false", "off")


def _para_is_bold_title(p_el, stripped: str) -> bool:
    """Nhận diện đoạn tiêu đề không dùng style Heading (ví dụ MỤC LỤC hoặc Câu 1 in đậm ở Profile B)."""
    if not stripped or len(stripped) > 140:
        return False
    runs = [r for r in p_el.findall(f".//{W}r") if "".join(t.text or "" for t in r.findall(f"{W}t")).strip()]
    if not runs:
        return False
    bold_runs = 0
    for r in runs:
        rPr = r.find(f"{W}rPr")
        if rPr is not None:
            b = rPr.find(f"{W}b")
            if b is not None and (b.get(f"{W}val") or "1").lower() not in ("0", "false", "off"):
                bold_runs += 1
    return bold_runs == len(runs)


def _para_has_non_text_content(p_el) -> bool:
    for tag in (f"{W}drawing", f"{W}pict", f"{W}br", f"{M}oMath", f"{M}oMathPara", f"{W}fldSimple", f"{W}fldChar"):
        if p_el.find(f".//{tag}") is not None:
            return True
    pPr = p_el.find(f"{W}pPr")
    if pPr is not None and (pPr.find(f"{W}sectPr") is not None or pPr.find(f"{W}pageBreakBefore") is not None):
        return True
    return False


def _table_has_visible_borders(tbl_el) -> bool:
    tblPr = tbl_el.find(f"{W}tblPr")
    if tblPr is None:
        return False
    bdr = tblPr.find(f"{W}tblBorders")
    if bdr is None:
        return tblPr.find(f"{W}tblStyle") is not None
    vals = {child.get(f"{W}val", "none") for child in bdr}
    return any(v not in ("none", "nil", "") for v in vals)


def _classify_caption(p_el, stripped: str) -> str | None:
    """Trả về 'table', 'figure', hoặc None nếu đoạn không phải Caption."""
    style_val = _para_style(p_el)
    is_caption_style = style_val.lower() == "caption"
    is_caption_text = bool(CAPTION_PREFIX_RE.match(stripped))
    if not (is_caption_style or is_caption_text):
        return None
    if TABLE_CAPTION_RE.match(stripped):
        return "table"
    if FIGURE_CAPTION_RE.match(stripped):
        return "figure"
    # Dự phòng đọc trường SEQ nếu có
    for fld in p_el.findall(f".//{W}fldSimple"):
        instr = (fld.get(f"{W}instr") or "").lower()
        if "bảng" in instr or "table" in instr:
            return "table"
        if "hình" in instr or "figure" in instr:
            return "figure"
    return None


def _is_figure_anchor(el) -> tuple[bool, bool]:
    """Kiểm tra phần tử liền trước Caption Hình có phải ảnh/khung ảnh không, và có keep_with_next không."""
    tag = etree.QName(el).localname
    if tag == "p":
        has_img = el.find(f".//{W}drawing") is not None or el.find(f".//{W}pict") is not None
        if has_img:
            return True, _has_keep_with_next(el)
        return False, False
    if tag == "tbl":
        if _is_code_table(el):
            return False, False
        rows = el.findall(f"{W}tr")
        if len(rows) == 1 and len(rows[0].findall(f"{W}tc")) == 1:
            cell_ps = rows[0].findall(f".//{W}p")
            has_kwn = any(_has_keep_with_next(cp) for cp in cell_ps)
            return True, has_kwn
    return False, False


def _extract_ieee_citations(text: str) -> set[int]:
    """Quét trích dẫn dạng IEEE ([1], [1, 2], [1]-[3], [1-3]) từ văn xuôi thân bài, loại trừ danh sách chỉ số/đoạn số."""
    cleaned = IEEE_NON_CITATION_BRACKET_RE.sub(" ", text)
    found: set[int] = set()
    for m in IEEE_RANGE_BRACKET_RE.finditer(cleaned):
        a, b = int(m.group(1)), int(m.group(2))
        if 1 <= a < b <= 300 and (b - a) <= 50:
            found.update(range(a, b + 1))
    for m in IEEE_RANGE_INNER_RE.finditer(cleaned):
        a, b = int(m.group(1)), int(m.group(2))
        if 1 <= a < b <= 300 and (b - a) <= 50:
            found.update(range(a, b + 1))
    for m in IEEE_SINGLE_LIST_RE.finditer(cleaned):
        nums = [int(part.strip()) for part in m.group(1).split(",")]
        # Danh sách bắt đầu từ 0 (ví dụ [0, 13]) là chỉ số mảng 0-based, không phải trích dẫn IEEE
        if any(n == 0 for n in nums):
            continue
        for num in nums:
            if 1 <= num <= 300:
                found.add(num)
    return found


def _extract_apa_citations(text: str) -> list[tuple[str, str]]:
    """Quét trích dẫn APA trong ngoặc (Tác giả, 2021) và tường thuật Tác giả (2021), tránh báo giả."""
    results: list[tuple[str, str]] = []
    seen: set[tuple[str, str]] = set()

    # 1. Dạng trong ngoặc: (Author, 2021) hoặc (Author1, 2021; Author2, 2022)
    for pm in PAREN_BLOCK_RE.finditer(text):
        inner = pm.group(1)
        for chunk in inner.split(";"):
            cm = APA_PAREN_CHUNK_RE.match(chunk.strip())
            if not cm:
                continue
            author_raw = cm.group(1).strip()
            year = cm.group(2).strip()
            if any(ch.isdigit() for ch in author_raw):
                continue
            first_word = author_raw.split()[0].lower().strip(".,;:")
            if first_word in NON_AUTHOR_WORDS or author_raw.lower() in NON_AUTHOR_WORDS:
                continue
            key = (author_raw, year)
            if key not in seen:
                seen.add(key)
                results.append(key)

    # 2. Dạng tường thuật: Author (2021), Author & Author2 (2021), Author et al. (2021)
    for nm in APA_NARRATIVE_RE.finditer(text):
        author_raw = nm.group(1).strip()
        year = nm.group(2).strip()
        first_word = author_raw.split()[0].lower().strip(".,;:")
        if first_word in NON_AUTHOR_WORDS:
            continue
        # Loại trường hợp đứng cuối tên tổ chức đã được trích dẫn trong ngoặc kế bên
        key = (author_raw, year)
        if key not in seen:
            seen.add(key)
            results.append(key)

    return results


def _apa_author_matches_ref(author_raw: str, year: str, ref_entries: list[str]) -> bool:
    """Kiểm tra một cặp (Tác giả, Năm) APA có khớp ít nhất 1 mục trong danh mục Tài liệu tham khảo."""
    year_digits = year[:4]
    cleaned = re.sub(r"\bet\s+al\.?\b|\bvà\s+cộng\s+sự\b", " ", author_raw, flags=re.IGNORECASE)
    tokens = [
        tok.lower()
        for tok in re.findall(r"[A-Za-zÀ-ỹ]{2,}", cleaned)
        if tok.lower() not in AUTHOR_STOP_TOKENS
    ]
    if not tokens:
        return True

    primary = tokens[0]
    for ref in ref_entries:
        if year_digits not in ref:
            continue
        ref_low = ref.lower()
        # Khớp trực tiếp họ/từ khóa đầu tiên hoặc tỷ lệ khớp >= 50% từ khóa tác giả/tổ chức
        matched = sum(1 for tok in tokens if re.search(rf"(?<!\w){re.escape(tok)}(?!\w)", ref_low))
        if re.search(rf"(?<!\w){re.escape(primary)}(?!\w)", ref_low) and matched >= max(1, (len(tokens) + 1) // 2):
            return True
    return False


def _doc_has_toc_field(doc_root) -> bool:
    """Kiểm tra tài liệu có trường Mục lục động TOC (không nhầm với TOF có cờ \\c)."""
    for instr_el in doc_root.findall(f".//{W}instrText"):
        instr = (instr_el.text or "").strip()
        if re.search(r"\bTOC\b", instr, re.IGNORECASE) and r"\c" not in instr.lower():
            return True
    for fld in doc_root.findall(f".//{W}fldSimple"):
        instr = (fld.get(f"{W}instr") or "").strip()
        if re.search(r"\bTOC\b", instr, re.IGNORECASE) and r"\c" not in instr.lower():
            return True
    return False


def _doc_has_omml_r_squared(doc_root) -> bool:
    """Phát hiện R^2 được viết trong công thức OMML (<m:sSup> với cơ số R và số mũ 2)."""
    for ssup in doc_root.findall(f".//{M}sSup"):
        e_node = ssup.find(f"{M}e")
        sup_node = ssup.find(f"{M}sup")
        if e_node is None or sup_node is None:
            continue
        base_txt = "".join(t.text or "" for t in e_node.findall(f".//{M}t")).strip()
        sup_txt = "".join(t.text or "" for t in sup_node.findall(f".//{M}t")).strip()
        if base_txt in ("R", "r") and sup_txt == "2":
            return True
    return False


def check_docx(
    docx_path: pathlib.Path,
    cliches: list[str],
    allow_header_emdash: bool = False,
    genre: str | None = None,
    rules_path: pathlib.Path | None = None,
) -> dict[str, list[str]]:
    """Chạy toàn bộ 12 nhóm kiểm tra trên một tệp .docx và trả về từ điển nhóm lỗi/cảnh báo."""
    if not docx_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp DOCX: {docx_path}")

    issues: dict[str, list[str]] = {
        "eastAsia_and_cjk_fonts": [],
        "em_en_dash": [],
        "ai_cliches": [],
        "heading_hierarchy": [],
        "static_captions": [],
        "tables_missing_tblHeader": [],
        "consecutive_empty_paras": [],
        "placeholders": [],
        "citation_bijection": [],
        "caption_placement": [],
        "typography_and_orphans": [],
        "genre_mandatory_gate": [],
    }

    with zipfile.ZipFile(docx_path, "r") as zin:
        xml_parts = [
            name for name in zin.namelist()
            if name == "word/document.xml"
            or re.match(r"^word/(header|footer)\d*\.xml$", name)
        ]
        # Kiểm tra bảng font toàn cục trong fontTable.xml / styles.xml / theme1.xml
        for aux_name in ("word/fontTable.xml", "word/styles.xml", "word/theme/theme1.xml"):
            if aux_name in zin.namelist():
                raw = zin.read(aux_name).decode("utf-8", errors="ignore")
                found_cjk = sorted({m.group(0) for m in CJK_RE.finditer(raw)})
                if found_cjk:
                    issues["eastAsia_and_cjk_fonts"].append(
                        f"{aux_name}: phát hiện khai báo font CJK fallback {found_cjk}"
                    )

        doc_root = etree.fromstring(zin.read("word/document.xml"))

        # 1. Kiểm tra rFonts/eastAsia trên tất cả run có chữ trong document/header/footer
        missing_ea_count = 0
        missing_ea_samples: list[str] = []
        for part_name in xml_parts:
            root = doc_root if part_name == "word/document.xml" else etree.fromstring(zin.read(part_name))
            for r in root.findall(f".//{W}r"):
                txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
                if not txt.strip():
                    continue
                rPr = r.find(f"{W}rPr")
                rFonts = rPr.find(f"{W}rFonts") if rPr is not None else None
                if rFonts is None or not rFonts.get(f"{W}eastAsia"):
                    missing_ea_count += 1
                    if len(missing_ea_samples) < 5:
                        missing_ea_samples.append(f"{part_name}: {txt.strip()[:40]!r}")
                else:
                    ea_val = rFonts.get(f"{W}eastAsia", "")
                    if CJK_RE.search(ea_val):
                        issues["eastAsia_and_cjk_fonts"].append(
                            f"{part_name}: run {txt.strip()[:30]!r} dùng w:eastAsia={ea_val!r}"
                        )
        if missing_ea_count:
            issues["eastAsia_and_cjk_fonts"].append(
                f"{missing_ea_count} run có chữ bị thiếu thuộc tính w:eastAsia (ví dụ: {', '.join(missing_ea_samples)})"
            )

        body = doc_root.find(f"{W}body")
        if body is None:
            return issues

        # Lọc các phần tử nội dung cấp 1 trong body (bỏ sectPr, bookmark) để kiểm tra quan hệ liền kề
        body_elems = [
            el for el in body
            if etree.QName(el).localname in ("p", "tbl")
        ]

        prev_heading_level = 0
        empty_streak = 0
        para_idx = 0
        tbl_idx = 0

        # Biến theo dõi cho các nhóm kiểm tra 9, 10, 11, 12
        last_open_heading: tuple[int, int, str, str] | None = None
        in_references_section = False
        body_prose_segments: list[str] = []
        ref_entries: list[str] = []
        candidate_headings: list[str] = []
        all_doc_text_chunks: list[str] = []

        for elem_idx, child in enumerate(body_elems):
            tag = etree.QName(child).localname
            if tag == "p":
                para_idx += 1
                txt = _para_text(child)
                stripped = txt.strip()
                style_val = _para_style(child)
                all_txt = _para_all_text_with_math(child).strip()
                if all_txt:
                    all_doc_text_chunks.append(all_txt)

                # 7. Đoạn trống liên tiếp
                if not stripped and not _para_has_non_text_content(child):
                    empty_streak += 1
                    if empty_streak == 2:
                        issues["consecutive_empty_paras"].append(
                            f"Đoạn #{para_idx - 1}..#{para_idx}: có từ 2 đoạn trống liên tiếp trở lên"
                        )
                else:
                    empty_streak = 0

                # Nếu đoạn có hình ảnh/công thức/trường động thì vẫn là nội dung đóng Heading mồ côi
                if not stripped:
                    if _para_has_non_text_content(child):
                        last_open_heading = None
                    continue

                # Nhận diện Heading và đoạn tiêu đề
                hm = HEADING_STYLE_RE.match(style_val)
                is_heading = hm is not None
                if is_heading or _para_is_bold_title(child, stripped) or style_val.lower() in ("title", "subtitle"):
                    candidate_headings.append(stripped)

                # Xác định ranh giới mục Tài liệu tham khảo
                is_ref_header = bool(REF_HEADING_RE.match(stripped)) and (is_heading or len(stripped) <= 70)
                if is_ref_header:
                    in_references_section = True
                elif in_references_section and hm and int(hm.group(1)) == 1:
                    in_references_section = False

                # 4. Heading bỏ cấp + 11a. Heading mồ côi
                if hm:
                    lvl = int(hm.group(1))
                    if prev_heading_level == 0 and lvl > 1:
                        issues["heading_hierarchy"].append(
                            f"Đoạn #{para_idx} ({style_val}): bắt đầu trực tiếp ở cấp {lvl} trước khi có Heading 1 ({stripped[:60]!r})"
                        )
                    elif prev_heading_level > 0 and lvl > prev_heading_level + 1:
                        issues["heading_hierarchy"].append(
                            f"Đoạn #{para_idx} ({style_val}): nhảy cấp từ Heading {prev_heading_level} sang Heading {lvl} ({stripped[:60]!r})"
                        )
                    prev_heading_level = lvl

                    # Kiểm tra Heading trước đó có bị mồ côi (đứng sát Heading cùng cấp hoặc cấp lớn hơn mà không có nội dung ở giữa)
                    if last_open_heading is not None:
                        prev_pidx, prev_lvl, prev_style, prev_txt = last_open_heading
                        if lvl == prev_lvl:
                            issues["typography_and_orphans"].append(
                                f"Đoạn #{prev_pidx} ({prev_style}): Heading mồ côi đứng sát Heading cùng cấp #{para_idx} không có nội dung ở giữa ({prev_txt[:60]!r})"
                            )
                        elif lvl < prev_lvl:
                            issues["typography_and_orphans"].append(
                                f"Đoạn #{prev_pidx} ({prev_style}): Heading mồ côi không có nội dung theo sau trước {style_val} ({prev_txt[:60]!r})"
                            )
                    last_open_heading = (para_idx, lvl, style_val, stripped)
                else:
                    # Bất kỳ đoạn có chữ/nội dung không phải Heading đều thỏa nội dung cho Heading trước đó
                    last_open_heading = None

                # Thu thập dữ liệu cho Nhóm 9 (citation_bijection)
                if in_references_section:
                    if not is_ref_header:
                        ref_entries.append(stripped)
                else:
                    prose_txt = _para_prose_text(child).strip()
                    if prose_txt:
                        body_prose_segments.append(prose_txt)

                # 5. Caption không phải trường động & 10. Vị trí Caption (caption_placement)
                cap_kind = _classify_caption(child, stripped)
                if cap_kind is not None or style_val.lower() == "caption" or bool(CAPTION_PREFIX_RE.match(stripped)):
                    has_field = (
                        child.find(f".//{W}fldSimple") is not None
                        or child.find(f".//{W}fldChar") is not None
                    )
                    if not has_field:
                        issues["static_captions"].append(
                            f"Đoạn #{para_idx}: chú thích gõ tĩnh không có field SEQ/STYLEREF ({stripped[:70]!r})"
                        )
                    if cap_kind == "table":
                        next_el = body_elems[elem_idx + 1] if elem_idx + 1 < len(body_elems) else None
                        if next_el is None or etree.QName(next_el).localname != "tbl":
                            issues["caption_placement"].append(
                                f"Đoạn #{para_idx}: Caption Bảng/Table phải nằm ngay trước bảng (<w:tbl>) ({stripped[:65]!r})"
                            )
                        if not _has_keep_with_next(child):
                            issues["caption_placement"].append(
                                f"Đoạn #{para_idx}: Caption Bảng/Table thiếu keep_with_next ({stripped[:65]!r})"
                            )
                    elif cap_kind == "figure":
                        prev_el = body_elems[elem_idx - 1] if elem_idx - 1 >= 0 else None
                        if prev_el is None:
                            issues["caption_placement"].append(
                                f"Đoạn #{para_idx}: Caption Hình/Figure phải nằm ngay sau đoạn ảnh hoặc khung chèn ảnh ({stripped[:65]!r})"
                            )
                        else:
                            is_anchor, anchor_kwn = _is_figure_anchor(prev_el)
                            if not is_anchor:
                                issues["caption_placement"].append(
                                    f"Đoạn #{para_idx}: Caption Hình/Figure phải nằm ngay sau đoạn ảnh hoặc khung chèn ảnh ({stripped[:65]!r})"
                                )
                            elif not anchor_kwn:
                                issues["caption_placement"].append(
                                    f"Đoạn #{para_idx}: Đoạn ảnh/khung ảnh liền trước Caption Hình/Figure thiếu keep_with_next ({stripped[:65]!r})"
                                )

                # 11b. Toán tử lập trình thô trong văn xuôi thường (bỏ qua Consolas & OMML)
                prose_only = _para_prose_text(child).strip()
                if prose_only:
                    ops_found = sorted(set(RAW_CODE_OP_RE.findall(prose_only)))
                    if ops_found:
                        issues["typography_and_orphans"].append(
                            f"Đoạn #{para_idx}: toán tử lập trình thô {ops_found} lọt vào văn xuôi thường ({prose_only[:75]!r})"
                        )

                # 2. Em-dash / En-dash trong văn xuôi
                if "\u2014" in stripped or "\u2013" in stripped:
                    is_profile_b_hdr = allow_header_emdash and para_idx == 1 and "MSSV" in stripped
                    if not is_profile_b_hdr:
                        issues["em_en_dash"].append(
                            f"Đoạn #{para_idx}: chứa dấu gạch ngang dài (—/–): {stripped[:80]!r}"
                        )

                # 3. Sáo ngữ AI & nhãn khuôn mẫu
                low = stripped.lower()
                for ph in cliches:
                    ph_low = ph.lower()
                    if re.search(rf"(?<!\w){re.escape(ph_low)}(?!\w)", low):
                        issues["ai_cliches"].append(
                            f"Đoạn #{para_idx}: chứa sáo ngữ {ph!r} trong {stripped[:80]!r}"
                        )
                if ROBOTIC_WRAPPER_RE.search(stripped):
                    issues["ai_cliches"].append(
                        f"Đoạn #{para_idx}: dùng nhãn khuôn mẫu lặp Kiến thức nền/Background knowledge ({stripped[:80]!r})"
                    )

                # 8. Placeholder sót
                for tok in PLACEHOLDER_TOKENS:
                    if tok.lower() in low:
                        issues["placeholders"].append(
                            f"Đoạn #{para_idx}: phát hiện placeholder {tok!r} ({stripped[:80]!r})"
                        )

            elif tag == "tbl":
                empty_streak = 0
                last_open_heading = None
                tbl_idx += 1
                rows = child.findall(f"{W}tr")
                ncols = len(rows[0].findall(f"{W}tc")) if rows else 0
                code_tbl = _is_code_table(child)

                # 6. Bảng dữ liệu >=2 hàng, >=2 cột có viền phải có <w:tblHeader/>
                if len(rows) >= 2 and ncols >= 2 and _table_has_visible_borders(child):
                    trPr = rows[0].find(f"{W}trPr")
                    if trPr is None or trPr.find(f"{W}tblHeader") is None:
                        first_txt = _para_text(rows[0]).strip()[:50]
                        issues["tables_missing_tblHeader"].append(
                            f"Bảng #{tbl_idx} ({len(rows)}x{ncols}): hàng tiêu đề thiếu <w:tblHeader/> ({first_txt!r})"
                        )

                # Quét văn bản trong ô bảng cho placeholder, sáo ngữ, trích dẫn, NDA & toán tử thô
                for r_i, tr in enumerate(rows):
                    for cell_p in tr.findall(f".//{W}p"):
                        c_all = _para_all_text_with_math(cell_p).strip()
                        if c_all:
                            all_doc_text_chunks.append(c_all)
                        c_txt = _para_text(cell_p).strip()
                        if not c_txt:
                            continue
                        c_low = c_txt.lower()
                        for tok in PLACEHOLDER_TOKENS:
                            if tok.lower() in c_low:
                                issues["placeholders"].append(
                                    f"Bảng #{tbl_idx} hàng {r_i + 1}: phát hiện placeholder {tok!r} ({c_txt[:70]!r})"
                                )
                        if not code_tbl:
                            for ph in cliches:
                                if re.search(rf"(?<!\w){re.escape(ph.lower())}(?!\w)", c_low):
                                    issues["ai_cliches"].append(
                                        f"Bảng #{tbl_idx} hàng {r_i + 1}: chứa sáo ngữ {ph!r} ({c_txt[:70]!r})"
                                    )
                            c_prose = _para_prose_text(cell_p).strip()
                            if c_prose:
                                if not in_references_section:
                                    body_prose_segments.append(c_prose)
                                ops_found = sorted(set(RAW_CODE_OP_RE.findall(c_prose)))
                                if ops_found:
                                    issues["typography_and_orphans"].append(
                                        f"Bảng #{tbl_idx} hàng {r_i + 1}: toán tử lập trình thô {ops_found} trong ô bảng văn xuôi ({c_prose[:70]!r})"
                                    )

        # 11a (cuối tài liệu). Heading mồ côi cuối tài liệu
        if last_open_heading is not None:
            prev_pidx, _prev_lvl, prev_style, prev_txt = last_open_heading
            issues["typography_and_orphans"].append(
                f"Đoạn #{prev_pidx} ({prev_style}): Heading mồ côi nằm ở cuối tài liệu không có nội dung theo sau ({prev_txt[:60]!r})"
            )

        # 9. Kiểm tra song ánh trích dẫn <-> Tài liệu tham khảo (citation_bijection)
        full_body_prose = "\n".join(body_prose_segments)
        ieee_cited = _extract_ieee_citations(full_body_prose)
        ieee_refs: set[int] = set()
        for entry in ref_entries:
            m_ieee = IEEE_REF_ENTRY_RE.match(entry)
            if m_ieee:
                ieee_refs.add(int(m_ieee.group(1)))

        if ieee_cited:
            for k in sorted(ieee_cited):
                if k not in ieee_refs:
                    issues["citation_bijection"].append(
                        f"Trích dẫn IEEE [{k}] xuất hiện trong thân bài nhưng thiếu mục [{k}] ở Tài liệu tham khảo."
                    )
        if ieee_refs:
            expected_nums = set(range(1, max(ieee_refs) + 1))
            skipped = sorted(expected_nums - ieee_refs)
            if skipped:
                issues["citation_bijection"].append(
                    f"Danh mục Tài liệu tham khảo IEEE bị bỏ sót số thứ tự: {[f'[{n}]' for n in skipped]}."
                )
            if ieee_cited:
                uncited = sorted(ieee_refs - ieee_cited)
                if uncited:
                    issues["citation_bijection"].append(
                        f"Mục Tài liệu tham khảo IEEE không được trích dẫn trong thân bài: {[f'[{n}]' for n in uncited]}."
                    )

        apa_cited = _extract_apa_citations(full_body_prose)
        for author_raw, year in apa_cited:
            if not _apa_author_matches_ref(author_raw, year, ref_entries):
                issues["citation_bijection"].append(
                    f"Trích dẫn APA ({author_raw}, {year}) không khớp mục nào trong Tài liệu tham khảo."
                )

        # 12. Cổng luật bắt buộc theo thể loại (genre_mandatory_gate)
        if genre:
            rules = load_mandatory_rules(rules_path)
            genres_map = rules.get("genres", {})
            if genre not in genres_map:
                valid_list = ", ".join(sorted(genres_map.keys()))
                issues["genre_mandatory_gate"].append(
                    f"Không tìm thấy thể loại {genre!r} trong mandatory_rules.toml (hợp lệ: {valid_list})."
                )
            else:
                g_cfg = genres_map[genre]
                # 12a. Kiểm tra các nhóm tiêu đề bắt buộc
                req_groups = g_cfg.get("required_heading_groups", [])
                for group in req_groups:
                    matched_group = False
                    for h_txt in candidate_headings:
                        for pat in group:
                            try:
                                if re.search(pat, h_txt, re.IGNORECASE):
                                    matched_group = True
                                    break
                            except re.error:
                                if pat.lower() in h_txt.lower():
                                    matched_group = True
                                    break
                        if matched_group:
                            break
                    if not matched_group:
                        issues["genre_mandatory_gate"].append(
                            f"Thể loại '{genre}': thiếu nhóm tiêu đề bắt buộc (cần khớp ít nhất 1 trong: {group})."
                        )

                # 12b. Số mục Tài liệu tham khảo tối thiểu
                min_refs = int(g_cfg.get("min_references", 0) or 0)
                if min_refs > 0 and len(ref_entries) < min_refs:
                    issues["genre_mandatory_gate"].append(
                        f"Thể loại '{genre}': số mục Tài liệu tham khảo ({len(ref_entries)}) thấp hơn mức tối thiểu ({min_refs})."
                    )

                # 12c. Yêu cầu trường Mục lục động TOC
                if bool(g_cfg.get("require_toc", False)) and not _doc_has_toc_field(doc_root):
                    issues["genre_mandatory_gate"].append(
                        f"Thể loại '{genre}': bắt buộc phải có trường Mục lục động (TOC) nhưng không tìm thấy."
                    )

                special_checks = set(g_cfg.get("special_checks", []) or [])
                full_all_text = "\n".join(all_doc_text_chunks)

                # 12d. Quét lộ thông tin mật / NDA
                if "nda_secret_scan" in special_checks:
                    global_inv = rules.get("global_invariants", {})
                    nda_patterns = list(CORE_NDA_SECRET_PATTERNS)
                    for pat in global_inv.get("nda_secret_patterns", []):
                        if pat not in nda_patterns:
                            nda_patterns.append(pat)
                    for chunk in all_doc_text_chunks:
                        for pat in nda_patterns:
                            if pat.lower() in chunk.lower():
                                issues["genre_mandatory_gate"].append(
                                    f"[nda_secret_scan] Phát hiện chuỗi nhạy cảm/NDA {pat!r} trong nội dung: {chunk[:75]!r}"
                                )
                                break

                # 12e. Kiểm tra chỉ số thống kê cốt lõi chuẩn APA JARS
                if "apa_jars_stats" in special_checks:
                    has_r2 = (
                        bool(re.search(r"(?:R\s*(?:²|\^2)|Adj\.?\s*R\s*(?:²|\^2|2)|\bR2\b)", full_all_text))
                        or _doc_has_omml_r_squared(doc_root)
                    )
                    has_p = bool(re.search(r"(?<![A-Za-z])p\s*[=<≤]\s*\.?\d+", full_all_text, re.IGNORECASE))
                    has_rmse_or_f = bool(re.search(r"\bRMSE\b|\bF\s*\(\s*\d+", full_all_text))
                    missing_stats = []
                    if not has_r2:
                        missing_stats.append("R²/R^2")
                    if not has_p:
                        missing_stats.append("p = / p <")
                    if not has_rmse_or_f:
                        missing_stats.append("RMSE hoặc F(df1, df2)")
                    if missing_stats:
                        issues["genre_mandatory_gate"].append(
                            f"[apa_jars_stats] Thiếu chỉ số thống kê cốt lõi chuẩn APA JARS: {', '.join(missing_stats)}."
                        )

    return issues


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Kiểm tra chất lượng tệp .docx (12 nhóm: font eastAsia, em/en-dash, sáo ngữ AI, heading, caption động & vị trí, tblHeader, đoạn trống, placeholder, song ánh trích dẫn, heading mồ côi/toán tử thô, luật bắt buộc theo thể loại)."
    )
    parser.add_argument("docx_files", nargs="+", help="Một hoặc nhiều tệp .docx cần kiểm tra.")
    parser.add_argument(
        "--style-de-ai",
        default=None,
        help="Đường dẫn tới style_de_ai.md (mặc định: ../references/style_de_ai.md).",
    )
    parser.add_argument(
        "--profile-b",
        action="store_true",
        help="Cho phép dấu em-dash (—) ở dòng 1 thông tin sinh viên theo mẫu Profile B (SV000001.docx).",
    )
    parser.add_argument(
        "--genre",
        default=None,
        help="Mã thể loại tài liệu (ví dụ: software_project, data_regression_report, research_imrad) để kích hoạt cổng luật bắt buộc.",
    )
    parser.add_argument(
        "--rules",
        default=None,
        help="Đường dẫn tới mandatory_rules.toml (mặc định: ../references/mandatory_rules.toml).",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Thoát với mã lỗi 1 nếu phát hiện bất kỳ vấn đề nào.",
    )
    return parser.parse_args()


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()

    default_style = pathlib.Path(__file__).resolve().parent.parent / "references" / "style_de_ai.md"
    style_path = pathlib.Path(args.style_de_ai).resolve() if args.style_de_ai else default_style
    cliches = load_cliches_from_style_doc(style_path)
    rules_path = pathlib.Path(args.rules).resolve() if args.rules else None

    total_issues_all = 0
    for raw_path in args.docx_files:
        p = pathlib.Path(raw_path).resolve()
        result = check_docx(
            p,
            cliches=cliches,
            allow_header_emdash=args.profile_b,
            genre=args.genre,
            rules_path=rules_path,
        )
        total = sum(len(v) for v in result.values())
        total_issues_all += total

        genre_tag = f", genre={args.genre}" if args.genre else ""
        print(f"\n=== CHECK DOCX v2: {p.name} (cliches_loaded={len(cliches)}{genre_tag}) ===")
        for cat, items in result.items():
            status = "OK" if not items else f"FOUND {len(items)}"
            print(f"  [{status}] {cat}")
            for msg in items[:10]:
                print(f"      - {msg}")
            if len(items) > 10:
                print(f"      ... (+{len(items) - 10} mục khác)")
        print(f"  SUMMARY: {'CLEAN (0 issues)' if total == 0 else f'{total} issue(s) detected'}")

    if args.strict and total_issues_all > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
