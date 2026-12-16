"""
Bộ khám phá tài liệu mẫu an toàn Windows, kho kịch bản học thuật chuẩn,
8 chế độ stress hồi quy thống kê và bộ giả lập người dùng đa lần thử.

Thiết kế:
- `discover_sample_corpus`: quét đệ quy tối đa 2 cấp, dùng `lstat()` bỏ qua NTFS
  ReparsePoint và tệp OneDrive chỉ lưu trên đám mây, lọc bỏ giấy tờ cá nhân nhạy cảm
  (CCCD, hóa đơn, học bạ, sơ yếu lý lịch...) và ẩn danh hoàn toàn tên tệp/PII.
- `build_builtin_scenarios`: 7 kịch bản học thuật trung tính trường/khoa (`UNI=0`, `PII=0`).
- `build_regression_stress_regimes`: 8 chế độ kiểm thử áp lực cho động cơ hồi quy.
- `generate_trial_perturbations`: sinh `K` lần thử giả lập thói quen ra lệnh thực tế
  của người dùng (khẩu ngữ, khắt khe, đảo thứ tự mục, nhiễu số liệu/NaN, đổi chuẩn trích dẫn,
  bổ sung công thức LaTeX nâng cao).
"""
from __future__ import annotations

import copy
import hashlib
import math
import os
import pathlib
import re
import stat
import unicodedata
from typing import Any

import numpy as np


# ---------------------------------------------------------------------------
# Hằng số an toàn hệ tệp Windows & bộ lọc dữ liệu nhạy cảm
# ---------------------------------------------------------------------------

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset({".pdf", ".docx", ".txt", ".md", ".csv"})

# Cờ thuộc tính tệp Windows (Win32 FILE_ATTRIBUTE_*)
WIN_ATTR_REPARSE_POINT = 0x0400
WIN_ATTR_OFFLINE = 0x1000
WIN_ATTR_RECALL_ON_OPEN = 0x00040000
WIN_ATTR_RECALL_ON_DATA_ACCESS = 0x00400000
WIN_ATTR_CLOUD_ONLY_MASK = (
    WIN_ATTR_OFFLINE | WIN_ATTR_RECALL_ON_OPEN | WIN_ATTR_RECALL_ON_DATA_ACCESS
)

IGNORED_DIR_NAMES: frozenset[str] = frozenset(
    {
        ".git",
        "node_modules",
        "__pycache__",
        "thesis-eval-runs",
        "eval_runs",
        ".venv",
        "venv",
        ".pytest_cache",
        ".mypy_cache",
    }
)

# Từ khóa tên tệp giấy tờ cá nhân / tài chính cần loại bỏ tuyệt đối khi quét cục bộ
SENSITIVE_FILENAME_KEYWORDS: tuple[str, ...] = (
    "cccd",
    "cmnd",
    "bhyt",
    "giaykhaisinh",
    "giay khai sinh",
    "hocba",
    "hoc ba",
    "hoadon",
    "hoa don",
    "hóa đơn",
    "invoice",
    "thumoinhaphoc",
    "thu moi nhap hoc",
    "phieuthongtin",
    "phieu thong tin",
    "phieuxacnhan",
    "phieu xac nhan",
    "so_yeu_ly_lich",
    "so yeu ly lich",
    "soyeulylich",
    "chungnhan",
    "chung nhan",
    "enrollment",
    "san luong",
    "sanluong",
    "passport",
    "ho chieu",
    "hochieu",
    "sao ke",
    "saoke",
    "bank_statement",
)

MAX_SCAN_FILE_BYTES = 25 * 1024 * 1024  # 25 MB để tránh đọc tệp nhị phân quá lớn

# Biểu thức ẩn danh hóa PII và đường dẫn tuyệt đối trong văn bản báo cáo
_WIN_USER_PATH_RE = re.compile(r"[A-Za-z]:\\(?:Users|Documents and Settings)\\[^\s\"'<>|]+", re.IGNORECASE)
_POSIX_USER_PATH_RE = re.compile(r"/(?:Users|home)/[^\s\"'<>|]+")
_EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
_PHONE_VN_RE = re.compile(r"(?<!\d)(?:\+84|0)[35789]\d{8}(?!\d)")
_LONG_NUMERIC_ID_RE = re.compile(r"(?<!\d)(?:\d{8,12})(?!\d)")
_MSSV_TAG_RE = re.compile(
    r"(?i)\b(mssv|mã\s*số\s*sinh\s*viên|student\s*id)\s*([:=#-]?)\s*(?!SV000001\b)[A-Za-z0-9_-]{5,15}\b"
)


def _strip_accents(text: str) -> str:
    """Chuyển chuỗi tiếng Việt sang không dấu để khớp từ khóa lọc tên tệp tin cậy."""
    replaced = text.replace("đ", "d").replace("Đ", "D")
    decomposed = unicodedata.normalize("NFD", replaced)
    return "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")


def _normalize_filename_token(name: str) -> tuple[str, str]:
    """Trả về hai dạng chuẩn hóa (có khoảng trắng và nối liền) để chặn mọi biến thể dấu/gạch dưới."""
    folded = _strip_accents(name).lower()
    spaced = re.sub(r"[_\-.\s]+", " ", folded).strip()
    compact = re.sub(r"[^a-z0-9]+", "", folded)
    return spaced, compact


def is_sensitive_filename(filename: str) -> bool:
    """Kiểm tra tên tệp có trùng từ khóa giấy tờ cá nhân nhạy cảm hay không."""
    raw_low = filename.lower()
    spaced, compact = _normalize_filename_token(filename)
    for kw in SENSITIVE_FILENAME_KEYWORDS:
        kw_low = kw.lower()
        if kw_low in raw_low:
            return True
        kw_spaced, kw_compact = _normalize_filename_token(kw)
        if kw_spaced and kw_spaced in spaced:
            return True
        if kw_compact and kw_compact in compact:
            return True
    return False


def redact_pii_text(text: str) -> str:
    """Che đường dẫn người dùng, email, số điện thoại và chuỗi mã định danh dài trong tóm tắt báo cáo."""
    if not text:
        return ""
    cleaned = _WIN_USER_PATH_RE.sub("<REDACTED_PATH>", str(text))
    cleaned = _POSIX_USER_PATH_RE.sub("<REDACTED_PATH>", cleaned)
    cleaned = _EMAIL_RE.sub("<REDACTED_EMAIL>", cleaned)
    cleaned = _PHONE_VN_RE.sub("<REDACTED_PHONE>", cleaned)
    cleaned = _MSSV_TAG_RE.sub(r"\1\2 <REDACTED_ID>", cleaned)
    cleaned = _LONG_NUMERIC_ID_RE.sub("<REDACTED_ID>", cleaned)
    return cleaned


def anonymize_path_label(path_str: str, fallback: str = "<LOCAL_DIR>") -> str:
    """Chuyển đường dẫn tuyệt đối thành nhãn an toàn không lộ tên tài khoản hệ điều hành."""
    if not path_str:
        return fallback
    p = pathlib.Path(path_str)
    redacted = redact_pii_text(str(p))
    if "<REDACTED_PATH>" in redacted:
        leaf = p.name or fallback
        return f"<USER_SCOPE>/{leaf}"
    return p.name if p.is_absolute() else str(p).replace("\\", "/")


def _is_unsafe_windows_entry(path_obj: pathlib.Path) -> tuple[bool, os.stat_result | None]:
    """Dùng lstat() kiểm tra ReparsePoint, symlink và tệp OneDrive cloud-only trước khi chạm dữ liệu.

    Lý do: trên Windows, mở tệp OneDrive placeholder hoặc junction vòng lặp có thể kích hoạt tải
    tệp bất ngờ từ đám mây hoặc gây treo tiến trình quét.
    """
    try:
        st = path_obj.lstat()
    except OSError:
        return True, None

    if stat.S_ISLNK(st.st_mode):
        return True, st

    attrs = int(getattr(st, "st_file_attributes", 0) or 0)
    if attrs & WIN_ATTR_REPARSE_POINT:
        return True, st
    if attrs & WIN_ATTR_CLOUD_ONLY_MASK:
        return True, st

    return False, st


def _quick_text_preview(path_obj: pathlib.Path, max_chars: int = 240) -> str:
    """Đọc nhanh đoạn xem trước ngắn để nhận diện sơ bộ mà không làm chậm quá trình quét."""
    ext = path_obj.suffix.lower()
    try:
        if ext in (".txt", ".md", ".csv"):
            raw = path_obj.read_text(encoding="utf-8", errors="ignore")
            return re.sub(r"\s+", " ", raw).strip()[:max_chars]
        if ext == ".docx":
            import docx

            doc = docx.Document(str(path_obj))
            parts = [p.text.strip() for p in doc.paragraphs[:12] if p.text and p.text.strip()]
            if not parts and doc.tables:
                for row in doc.tables[0].rows[:4]:
                    for cell in row.cells:
                        txt = cell.text.strip()
                        if txt:
                            parts.append(txt)
            return re.sub(r"\s+", " ", " ".join(parts)).strip()[:max_chars]
        if ext == ".pdf":
            import fitz

            with fitz.open(str(path_obj)) as pdf_doc:
                if len(pdf_doc) == 0:
                    return ""
                txt = pdf_doc[0].get_text("text") or ""
                return re.sub(r"\s+", " ", txt).strip()[:max_chars]
    except Exception:
        return ""
    return ""


def _infer_genre_hint_from_text(name: str, preview: str) -> str:
    """Ước lượng nhanh thể loại gợi ý cho tài liệu khám phá (sẽ được intake_confidence chấm lại đầy đủ)."""
    blob = _strip_accents(f"{name} {preview}".lower())
    rules = (
        ("network_exam", ("vlsm", "flsm", "subnet", "ripv2", "ospf", "packet tracer", "vlan", "mang may tinh")),
        ("data_regression_report", ("hoi quy", "regression", "ols", "vif", "rmse", "loocv", "durbin")),
        ("lab_report", ("lab ", "thuc hanh", "phieu nop bai", "#include", "int main", "test case")),
        ("software_project", ("do an phan mem", "srs", "use case", "erd", "class diagram", "rest api")),
        ("research_imrad", ("imrad", "nghien cuu khoa hoc", "abstract", "ablation", "baseline")),
        ("essay_political_social", ("tieu luan", "triet hoc", "kinh te chinh tri", "duy vat", "tu tuong")),
        ("math_stem_solutions", ("dai so tuyen tinh", "gram-schmidt", "khu gauss", "tri rieng", "ma tran", "tich phan")),
        ("exam_answer_sheet", ("de thi", "phieu tra loi", "bai thi", "cau 1", "kiem tra")),
    )
    for genre_id, keywords in rules:
        if any(kw in blob for kw in keywords):
            return genre_id
    return "auto"


def discover_sample_corpus(
    scan_dirs: list[str],
    max_files: int = 20,
    anonymize: bool = True,
) -> list[dict[str, Any]]:
    """Quét đệ quy tối đa 2 cấp tìm tài liệu mẫu học thuật an toàn trên Windows và ẩn danh hóa.

    Tham số:
    - scan_dirs: danh sách thư mục cần quét.
    - max_files: giới hạn tối đa số tệp trả về (mặc định 20).
    - anonymize: khi True, gắn nhãn trung tính `discovered_sample_01<ext>` và che toàn bộ PII/đường dẫn.
    """
    if not scan_dirs or max_files <= 0:
        return []

    candidates: list[tuple[str, pathlib.Path, os.stat_result]] = []
    seen_realpaths: set[str] = set()

    for raw_dir in scan_dirs:
        if not raw_dir:
            continue
        root = pathlib.Path(raw_dir)
        unsafe_root, root_st = _is_unsafe_windows_entry(root)
        if unsafe_root or root_st is None or not stat.S_ISDIR(root_st.st_mode):
            continue

        # Duyệt BFS có kiểm soát độ sâu tối đa 2 cấp thư mục con (depth 0, 1, 2)
        queue: list[tuple[pathlib.Path, int]] = [(root, 0)]
        while queue:
            cur_dir, depth = queue.pop(0)
            try:
                entries = sorted(cur_dir.iterdir(), key=lambda item: item.name.lower())
            except OSError:
                continue

            for entry in entries:
                name = entry.name
                if not name or name.startswith("~$"):
                    continue

                unsafe, st = _is_unsafe_windows_entry(entry)
                if unsafe or st is None:
                    continue

                if stat.S_ISDIR(st.st_mode):
                    if name.lower() in IGNORED_DIR_NAMES or name.startswith("."):
                        continue
                    if depth < 2:
                        queue.append((entry, depth + 1))
                    continue

                if not stat.S_ISREG(st.st_mode):
                    continue

                ext = entry.suffix.lower()
                if ext not in SUPPORTED_EXTENSIONS:
                    continue
                if st.st_size <= 0 or st.st_size > MAX_SCAN_FILE_BYTES:
                    continue
                if is_sensitive_filename(name):
                    continue

                key = os.path.normcase(os.path.abspath(str(entry)))
                if key in seen_realpaths:
                    continue
                seen_realpaths.add(key)

                try:
                    rel_key = str(entry.relative_to(root)).lower()
                except ValueError:
                    rel_key = name.lower()
                candidates.append((rel_key, entry, st))

    candidates.sort(key=lambda item: (item[0], item[1].name.lower()))
    selected = candidates[: int(max_files)]

    discovered: list[dict[str, Any]] = []
    for idx, (_rel_key, path_obj, st) in enumerate(selected, start=1):
        ext = path_obj.suffix.lower()
        sample_id = f"discovered_sample_{idx:02d}"
        display_label = f"{sample_id}{ext}" if anonymize else path_obj.name
        raw_preview = _quick_text_preview(path_obj)
        safe_preview = redact_pii_text(raw_preview) if anonymize else raw_preview
        inferred_genre = _infer_genre_hint_from_text(path_obj.name, raw_preview)

        discovered.append(
            {
                "sample_id": sample_id,
                "display_label": display_label,
                "extension": ext,
                "size_bytes": int(st.st_size),
                "path": str(path_obj),
                "preview": safe_preview,
                "inferred_genre": inferred_genre,
                "anonymized": bool(anonymize),
            }
        )

    return discovered


# ---------------------------------------------------------------------------
# 7 Kịch bản học thuật chuẩn (100% trung tính trường/khoa, không PII)
# ---------------------------------------------------------------------------


def build_builtin_scenarios() -> list[dict[str, Any]]:
    """Cung cấp 7 kịch bản học thuật chuẩn đại diện cho các thể loại trọng tâm của Thesis."""
    return [
        {
            "scenario_id": "network_exam",
            "title": "Bài thi & Lab Mạng máy tính (VLSM & OSPF)",
            "source_kind": "builtin",
            "source_label": "builtin:network_exam",
            "expected_genre": "network_exam",
            "recommended_profile": "B",
            "citation_style": "ieee",
            "blueprint_id": "network_exam_custom",
            "source_domain": "operating_systems_networks",
            "source_query": "computer networking tcp ip routing subnetting ospf",
            "needs_geometry_plot": None,
            "query": "chia mạng con VLSM bảng địa chỉ IP cấu hình định tuyến OSPF VLAN trunking",
            "base_user_prompt": (
                "Hãy giải chi tiết bài thi Mạng máy tính theo Profile B, lập bảng địa chỉ IP VLSM chính xác "
                "và trình bày đầy đủ lệnh cấu hình Cisco IOS cho định tuyến OSPF."
            ),
            "prompt_document": (
                "ĐỀ KIỂM TRA THỰC HÀNH MẠNG MÁY TÍNH\n"
                "Thời gian làm bài: 60 phút. Định dạng nộp: DOCX Profile B, font Times New Roman 12pt.\n"
                "Câu 1 (4 điểm): Cho dải địa chỉ mạng 172.16.40.0/24. Thực hiện chia mạng con theo kỹ thuật VLSM "
                "cho 4 phân mạng: Phòng Kỹ thuật cần 58 host, Phòng Nghiệp vụ cần 26 host, Phòng Máy chủ cần 12 host "
                "và liên kết WAN điểm-điểm giữa hai Router R1 và R2 cần 2 host. Lập bảng địa chỉ IP gồm Network ID, "
                "Subnet Mask, dải địa chỉ khả dụng và Broadcast.\n"
                "Câu 2 (6 điểm): Thiết kế cấu hình VLAN 10 và VLAN 20 kết hợp trunking 802.1Q trên Switch, "
                "cấu hình định tuyến động OSPF vùng 0 trên Router Cisco IOS với wildcard mask chuẩn xác và kiểm tra "
                "kết nối thông suốt trong Packet Tracer.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"N_{\text{host}} = 2^{32 - p} - 2 \ge 58 \implies p = 26",
                r"\text{Mask}_{/26} = 255.255.255.192,\quad \Delta = 2^6 = 64",
            ],
            "math_payload": {
                "kind": "linear_system",
                "A": [[1.0, 1.0, 1.0], [2.0, -1.0, 1.0], [1.0, 2.0, -1.0]],
                "b": [96.0, 46.0, 56.0],
                "x_reg": [10.0, 20.0, 30.0, 40.0, 50.0, 60.0, 70.0, 80.0],
                "y_reg": [4.2, 6.9, 9.8, 12.6, 15.5, 18.2, 21.1, 24.0],
            },
        },
        {
            "scenario_id": "lab_report",
            "title": "Phiếu nộp bài thực hành Lab Cấu trúc dữ liệu",
            "source_kind": "builtin",
            "source_label": "builtin:lab_report",
            "expected_genre": "lab_report",
            "recommended_profile": "B",
            "citation_style": "ieee",
            "blueprint_id": "lab_sheet",
            "source_domain": "algorithms_cs",
            "source_query": "algorithms data structures priority queue binary heap",
            "needs_geometry_plot": None,
            "query": "mục tiêu thực hành môi trường cài đặt mã nguồn hàng đợi ưu tiên bảng test case",
            "base_user_prompt": (
                "Hãy hoàn thiện phiếu nộp bài thực hành Lab 3 bằng tiếng Việt gọn gàng chuẩn Profile B, "
                "có đủ mục tiêu, môi trường thực thi, mã nguồn sạch không lộ khóa bí mật và bảng Test Case."
            ),
            "prompt_document": (
                "BÁO CÁO THỰC HÀNH - PHIẾU NỘP BÀI LAB 3\n"
                "Môn học: Cấu trúc dữ liệu và Giải thuật. Hình thức nộp: Phiếu thực hành Profile B.\n"
                "Câu 1 (3 điểm): Trình bày mục tiêu thực hành và mô tả môi trường thực hành lập trình C/Python.\n"
                "Câu 2 (7 điểm): Cài đặt cấu trúc hàng đợi ưu tiên bằng đống nhị phân (Binary Heap) hỗ trợ "
                "thao tác chèn và trích phần tử nhỏ nhất trong thời gian O(log n), trình bày mã nguồn đầy đủ, "
                "lập bảng Test Case kiểm thử biên và viết nhận xét sau khi thực hành.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"T_{\text{push}}(n) = O(\log_2 n),\quad T_{\text{peek}}(n) = O(1)",
                r"\text{parent}(i) = \left\lfloor \frac{i - 1}{2} \right\rfloor",
            ],
            "math_payload": {
                "kind": "regression",
                "x_reg": [100.0, 200.0, 400.0, 800.0, 1600.0, 3200.0, 6400.0, 12800.0],
                "y_reg": [0.18, 0.39, 0.85, 1.82, 3.91, 8.20, 17.50, 36.80],
            },
        },
        {
            "scenario_id": "data_regression_report",
            "title": "Báo cáo Phân tích dữ liệu & Hồi quy tuyến tính OLS",
            "source_kind": "builtin",
            "source_label": "builtin:data_regression_report",
            "expected_genre": "data_regression_report",
            "recommended_profile": "A",
            "citation_style": "apa7",
            "blueprint_id": "data_regression_report",
            "source_domain": "probability_statistics_regression",
            "source_query": "linear regression ols diagnostics cook distance vif loocv",
            "needs_geometry_plot": "2d",
            "query": "hồi quy tuyến tính OLS hệ số R-squared RMSE kiểm định phần dư VIF LOOCV",
            "base_user_prompt": (
                "Soạn báo cáo phân tích dữ liệu và hồi quy tuyến tính hoàn chỉnh chuẩn APA 7 JARS, "
                "trình bày công thức OLS bằng Word Equation OMML, bảng chẩn đoán phần dư, LOOCV và trích dẫn chuẩn."
            ),
            "prompt_document": (
                "BÁO CÁO PHÂN TÍCH DỮ LIỆU, THỐNG KÊ VÀ HỒI QUY TUYẾN TÍNH\n"
                "Yêu cầu định dạng: Profile A, font Times New Roman 13pt, giãn dòng 1.3, trích dẫn APA 7.\n"
                "Câu 1 (2.5 điểm): Trình bày bài toán nghiên cứu, mô tả tập dữ liệu thực nghiệm gồm biến độc lập x "
                "(số giờ tự học mỗi tuần) và biến phụ thuộc y (điểm đánh giá học phần).\n"
                "Câu 2 (4.5 điểm): Ước lượng mô hình hồi quy tuyến tính OLS (Ordinary Least Squares), báo cáo đầy đủ "
                "R-squared, Adjusted R^2, RMSE, thống kê F, p-value, khoảng tin cậy 95% CI và so sánh bậc đa thức qua BIC/LOOCV.\n"
                "Câu 3 (3.0 điểm): Kiểm định giả định phần dư (Shapiro-Wilk, Durbin-Watson, Breusch-Pagan, VIF đa cộng tuyến, "
                "Cook's D ngoại lai) và thảo luận giới hạn suy diễn.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"\hat{\beta} = (X^T X)^{-1} X^T y",
                r"\text{LOOCV}_{\text{RMSE}} = \sqrt{\frac{1}{n} \sum_{i=1}^{n} \left(\frac{e_i}{1 - h_{ii}}\right)^2}",
            ],
            "math_payload": {
                "kind": "regression",
                "x_reg": [2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0, 9.0, 10.0, 11.0, 12.0, 14.0],
                "y_reg": [4.3, 4.8, 5.4, 5.9, 6.3, 6.9, 7.2, 7.7, 8.2, 8.5, 8.9, 9.5],
            },
        },
        {
            "scenario_id": "research_imrad",
            "title": "Báo cáo Nghiên cứu khoa học chuẩn IMRaD",
            "source_kind": "builtin",
            "source_label": "builtin:research_imrad",
            "expected_genre": "research_imrad",
            "recommended_profile": "A",
            "citation_style": "ieee",
            "blueprint_id": "research_imrad",
            "source_domain": "research_methodology_standards",
            "source_query": "research design quantitative methodology experimental benchmark",
            "needs_geometry_plot": None,
            "query": "IMRaD tóm tắt mở đầu phương pháp thực nghiệm kết quả thảo luận baseline định lượng",
            "base_user_prompt": (
                "Viết báo cáo nghiên cứu khoa học theo đúng cấu trúc IMRaD gồm Tóm tắt, Mở đầu, Tổng quan, "
                "Phương pháp, Kết quả và Thảo luận kèm chỉ số thống kê APA JARS và danh mục tài liệu tham khảo IEEE."
            ),
            "prompt_document": (
                "ĐỀ CƯƠNG BÁO CÁO NGHIÊN CỨU KHOA HỌC SINH VIÊN (CHUẨN IMRaD)\n"
                "Định dạng: Profile A, font Times New Roman 13pt, chuẩn trích dẫn IEEE.\n"
                "Câu 1 (2 điểm): Viết Tóm tắt (Abstract), câu hỏi nghiên cứu và khoảng trống nghiên cứu (Research Gap).\n"
                "Câu 2 (3 điểm): Thiết kế thực nghiệm định lượng, mô tả nhóm đối chứng (Baseline) và nhóm can thiệp "
                "kèm phân tích loại bỏ thành phần (Ablation Study).\n"
                "Câu 3 (5 điểm): Báo cáo Kết quả và Thảo luận với đầy đủ chỉ số R^2, F, p-value, RMSE, "
                "đánh giá ý nghĩa thực tiễn và Kết luận.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"F_1 = \frac{2 \cdot \text{Precision} \cdot \text{Recall}}{\text{Precision} + \text{Recall}}",
                r"d = \frac{\bar{x}_1 - \bar{x}_0}{s_{\text{pooled}}}",
            ],
            "math_payload": {
                "kind": "regression",
                "x_reg": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0, 9.0, 10.0],
                "y_reg": [61.2, 64.5, 68.1, 71.0, 74.8, 77.6, 80.5, 83.2, 86.1, 88.9],
            },
        },
        {
            "scenario_id": "essay_political_social",
            "title": "Tiểu luận Triết học & Khoa học xã hội (APA 7)",
            "source_kind": "builtin",
            "source_label": "builtin:essay_political_social",
            "expected_genre": "essay_political_social",
            "recommended_profile": "A",
            "citation_style": "apa7",
            "blueprint_id": "essay",
            "source_domain": "political_theory_vn",
            "source_query": "triet hoc mac lenin phep bien chung duy vat van kien dai hoi",
            "needs_geometry_plot": None,
            "query": "tiểu luận triết học Mác - Lênin quy luật lượng chất phép biện chứng duy vật liên hệ thực tiễn",
            "base_user_prompt": (
                "Viết bài tiểu luận Triết học Mác - Lênin về vận dụng quy luật lượng chất vào rèn luyện "
                "phương pháp tự học đại học, có Mục lục động, hai chương lập luận chặt chẽ và TLTK chuẩn APA 7."
            ),
            "prompt_document": (
                "YÊU CẦU VIẾT TIỂU LUẬN MÔN TRIẾT HỌC MÁC - LÊNIN\n"
                "Định dạng: Profile A, font Times New Roman 13pt, giãn dòng 1.3, có Mục lục động, trích dẫn APA 7.\n"
                "Câu 1 (4 điểm): Trình bày cơ sở lý luận của quy luật chuyển hóa từ những thay đổi về lượng "
                "dẫn đến những thay đổi về chất và ngược lại trong phép biện chứng duy vật.\n"
                "Câu 2 (4 điểm): Liên hệ thực tiễn và vận dụng ý nghĩa phương pháp luận vào rèn luyện phương pháp tự học "
                "của sinh viên đại học trong bối cảnh chuyển đổi số.\n"
                "Câu 3 (2 điểm): Trình bày Kết luận, bảng tổng hợp giải pháp và danh mục Tài liệu tham khảo tối thiểu 3 nguồn.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"\Delta Q = f(\Delta L),\quad L \ge L_{\text{ngưỡng}}",
            ],
            "math_payload": {
                "kind": "regression",
                "x_reg": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
                "y_reg": [5.1, 5.5, 6.0, 6.5, 7.1, 7.6, 8.2, 8.7],
            },
        },
        {
            "scenario_id": "software_project",
            "title": "Báo cáo Đồ án Phần mềm & Kiến trúc hệ thống",
            "source_kind": "builtin",
            "source_label": "builtin:software_project",
            "expected_genre": "software_project",
            "recommended_profile": "A",
            "citation_style": "apa7",
            "blueprint_id": "formal_report",
            "source_domain": "databases_software_eng",
            "source_query": "software engineering clean architecture database design testing",
            "needs_geometry_plot": None,
            "query": "đồ án phần mềm đặc tả yêu cầu SRS Use Case ERD kiến trúc phân lớp kiểm thử REST API",
            "base_user_prompt": (
                "Soạn báo cáo đồ án phần mềm chuẩn 5 chương có Mục lục động, ma trận truy vết SRS, "
                "mã nguồn sạch không chứa khóa bí mật NDA, bảng Test Case và Tài liệu tham khảo APA 7."
            ),
            "prompt_document": (
                "ĐỀ BÀI ĐỒ ÁN MÔN HỌC CÔNG NGHỆ PHẦN MỀM\n"
                "Hình thức nộp: Báo cáo đồ án phần mềm 5 chương, Profile A, Mục lục động, trích dẫn APA 7.\n"
                "Câu 1 (2 điểm): Trình bày Mở đầu, bài toán quản lý lịch thực hành và cơ sở lý thuyết kiến trúc hệ thống.\n"
                "Câu 2 (4 điểm): Phân tích đặc tả yêu cầu (SRS), lập ma trận truy vết từ REQ sang Use Case, ERD và Class Diagram.\n"
                "Câu 3 (4 điểm): Mô tả cài đặt REST API sạch (không lộ khóa bí mật), xây dựng bảng Test Case kiểm thử hệ thống "
                "và tổng kết hướng phát triển.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"U = \frac{T_{\text{used}}}{T_{\text{total}}} \times 100\%",
            ],
            "math_payload": {
                "kind": "regression",
                "x_reg": [10.0, 20.0, 40.0, 60.0, 80.0, 100.0, 120.0, 150.0],
                "y_reg": [14.0, 22.5, 39.2, 56.1, 74.0, 91.5, 108.8, 134.2],
            },
        },
        {
            "scenario_id": "math_stem_solutions",
            "title": "Bài giải Toán học & Đại số tuyến tính (STEM)",
            "source_kind": "builtin",
            "source_label": "builtin:math_stem_solutions",
            "expected_genre": "math_stem_solutions",
            "recommended_profile": "A",
            "citation_style": "apa7",
            "blueprint_id": "math_stem_custom",
            "source_domain": "linear_algebra",
            "source_query": "linear algebra eigenvalues diagonalization gram schmidt matrix",
            "needs_geometry_plot": "3d",
            "query": "đại số tuyến tính khử Gauss chéo hóa ma trận trị riêng vector riêng trực giao hóa Gram-Schmidt",
            "base_user_prompt": (
                "Trình bày lời giải hoàn chỉnh các bài tập Đại số tuyến tính bằng công thức Word Equation OMML "
                "từ LaTeX, kèm kiểm chứng chéo nghiệm hệ phương trình, chéo hóa ma trận và hình minh họa 3D nét đứt."
            ),
            "prompt_document": (
                "BÀI TẬP LỚN ĐẠI SỐ TUYẾN TÍNH VÀ ỨNG DỤNG STEM\n"
                "Định dạng: Profile A, công thức toán trình bày chuẩn Word Equation OMML.\n"
                "Câu 1 (3.5 điểm): Giải hệ phương trình tuyến tính bằng phương pháp khử Gauss và kiểm chứng chuẩn dư.\n"
                "Câu 2 (3.5 điểm): Tìm trị riêng, vector riêng và thực hiện chéo hóa ma trận đối xứng A = P D P^{-1}.\n"
                "Câu 3 (3.0 điểm): Áp dụng quá trình trực giao hóa Gram-Schmidt trong không gian Euclid R^3 "
                "và minh họa hình học không gian 3D.\n"
                "Tổng điểm: 10 điểm.\n"
            ),
            "latex_samples": [
                r"A = P D P^{-1},\quad \det(A - \lambda I) = 0",
                r"u_k = v_k - \sum_{j=1}^{k-1} \frac{\langle v_k, u_j \rangle}{\langle u_j, u_j \rangle} u_j",
                r"\int_{0}^{1} (3x^2 + 2x)\,dx = \left[ x^3 + x^2 \right]_{0}^{1} = 2",
            ],
            "math_payload": {
                "kind": "matrix_and_system",
                "A": [[4.0, 1.0, 0.0], [1.0, 3.0, 1.0], [0.0, 1.0, 2.0]],
                "b": [5.0, 5.0, 3.0],
                "M_sym": [[4.0, 1.0], [1.0, 4.0]],
                "x_reg": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
                "y_reg": [3.0, 5.1, 6.9, 9.2, 11.0, 12.9, 15.1, 17.0],
            },
        },
    ]


# ---------------------------------------------------------------------------
# 8 Chế độ kiểm thử áp lực hồi quy thống kê (Stress Regimes)
# ---------------------------------------------------------------------------


def build_regression_stress_regimes() -> list[dict[str, Any]]:
    """Tạo đúng 8 chế độ stress hồi quy thống kê phủ toàn bộ biên số học & chẩn đoán."""
    rng1 = np.random.default_rng(70)
    x1 = np.linspace(1.0, 20.0, 20)
    y1 = 2.5 + 1.8 * x1 + rng1.normal(0.0, 0.25, size=x1.shape)

    # R2: đối xứng quanh 0 để x và x^2 trực giao hoàn toàn (VIF = 1.0), tránh báo giả đa cộng tuyến
    rng2 = np.random.default_rng(5)
    x2 = np.linspace(-4.0, 4.0, 21)
    y2 = 3.0 - 1.4 * x2 + 0.85 * (x2 ** 2) + rng2.normal(0.0, 0.30, size=x2.shape)

    # R3: Bộ Anscombe III kinh điển có 1 điểm ngoại lai thẳng đứng (Cook's D rất cao)
    x3 = [10.0, 8.0, 13.0, 9.0, 11.0, 14.0, 6.0, 4.0, 12.0, 7.0, 5.0]
    y3 = [7.46, 6.77, 12.74, 7.11, 7.81, 8.84, 6.08, 5.39, 8.15, 6.42, 5.73]

    # R4: Điểm đòn bẩy cực đoan che khuất phần dư (Leverage Masking, h_44 = 1.0)
    x4 = [0.0, 0.0, 0.0, 0.0, 100.0]
    y4 = [1.0, 1.1, 0.9, 1.0, 500.0]

    # R5: Đa cộng tuyến nghiêm trọng (2 cột gần phụ thuộc tuyến tính, VIF >> 50)
    rng5 = np.random.default_rng(19)
    c1 = np.linspace(1.0, 24.0, 24)
    c2 = 2.0 * c1 + rng5.normal(0.0, 0.02, size=c1.shape)
    X5 = np.column_stack([c1, c2])
    y5 = 4.0 + 1.5 * c1 + 0.6 * c2 + rng5.normal(0.0, 0.40, size=c1.shape)

    # R6: Dữ liệu tuyến tính khớp tuyệt đối không nhiễu ở thang đo lớn 1e7
    x6 = [float(k) * 1.0e7 for k in range(1, 13)]
    y6 = [5.0e7 + 2.5 * xv for xv in x6]

    # R7: Dữ liệu bẩn thực tế có lẫn NaN ở cả x và y
    x7 = [1.0, 2.0, 3.0, float("nan"), 5.0, 6.0, 7.0, 8.0, 9.0, 10.0, 11.0, 12.0]
    y7 = [3.1, 5.0, 7.2, 9.0, 10.9, float("nan"), 15.1, 16.9, 19.2, 21.0, 22.8, 25.1]

    # R8: Mẫu bão hòa bậc tự do (n = 3, degree = 2 => p = 3, df_resid = 0)
    x8 = [1.0, 2.0, 3.0]
    y8 = [2.0, 5.0, 10.0]

    return [
        {
            "regime_id": "R1_clean_linear",
            "title": "R1: Tuyến tính chuẩn nhiễu Gauss nhẹ",
            "description": "Dữ liệu tuyến tính sạch nhiễu nhỏ; kiểm tra OLS chính xác và không bật nhầm dự phòng.",
            "x": [round(float(v), 6) for v in x1],
            "y": [round(float(v), 6) for v in y1],
            "degree": 1,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": [],
            "forbid_fallbacks": ["huber", "ransac", "ridge"],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": True,
            "expect_warnings": False,
            "expect_clean_n": 20,
            "is_multivariate": False,
        },
        {
            "regime_id": "R2_quadratic_curvature",
            "title": "R2: Phi tuyến bậc 2 (chọn bậc BIC/LOOCV)",
            "description": "Dữ liệu cong bậc 2 đối xứng; kiểm tra compare_regression_models chọn đúng bậc 2.",
            "x": [round(float(v), 6) for v in x2],
            "y": [round(float(v), 6) for v in y2],
            "degree": 2,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": [],
            "forbid_fallbacks": ["huber", "ransac"],
            "compare_degrees": (1, 2, 3),
            "expect_selected_degree": 2,
            "expect_loocv_finite": True,
            "expect_warnings": False,
            "expect_clean_n": 21,
            "is_multivariate": False,
        },
        {
            "regime_id": "R3_anscombe_outlier",
            "title": "R3: Ngoại lai Anscombe (Cook's D cao)",
            "description": "Bộ Anscombe III chứa điểm ngoại lai mạnh; kỳ vọng phát hiện Cook's D và bật Huber/RANSAC.",
            "x": x3,
            "y": y3,
            "degree": 1,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": ["huber", "ransac"],
            "require_any_expected_fallback": True,
            "forbid_fallbacks": [],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": True,
            "expect_warnings": True,
            "expect_clean_n": 11,
            "is_multivariate": False,
        },
        {
            "regime_id": "R4_extreme_leverage",
            "title": "R4: Đòn bẩy cực đoan che khuất phần dư",
            "description": "x=[0,0,0,0,100], y=[1,1.1,0.9,1,500]; kỳ vọng chống leverage masking và bật Huber/RANSAC.",
            "x": x4,
            "y": y4,
            "degree": 1,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": ["huber", "ransac"],
            "require_any_expected_fallback": True,
            "forbid_fallbacks": [],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": False,
            "expect_warnings": True,
            "expect_clean_n": 5,
            "is_multivariate": False,
        },
        {
            "regime_id": "R5_severe_multicollinearity",
            "title": "R5: Đa cộng tuyến nghiêm trọng (VIF > 50)",
            "description": "Đa biến 2 cột gần phụ thuộc tuyến tính; kỳ vọng max_vif > 50 và kích hoạt RidgeCV.",
            "x": [[round(float(a), 6), round(float(b), 6)] for a, b in X5],
            "y": [round(float(v), 6) for v in y5],
            "degree": 1,
            "feature_names": ["x_1", "x_2"],
            "nan_policy": "raise",
            "expected_fallbacks": ["ridge"],
            "require_any_expected_fallback": False,
            "forbid_fallbacks": [],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": True,
            "expect_warnings": True,
            "expect_clean_n": 24,
            "is_multivariate": True,
        },
        {
            "regime_id": "R6_noiseless_collinear_scale",
            "title": "R6: Tuyến tính sạch thang đo lớn 1e7",
            "description": "Khớp tuyệt đối không nhiễu ở thang 10^7; kỳ vọng KHÔNG kích hoạt giả Huber/RANSAC.",
            "x": x6,
            "y": y6,
            "degree": 1,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": [],
            "forbid_fallbacks": ["huber", "ransac"],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": True,
            "expect_warnings": False,
            "expect_clean_n": 12,
            "is_multivariate": False,
        },
        {
            "regime_id": "R7_missing_nan_dirty",
            "title": "R7: Dữ liệu bẩn lẫn NaN (nan_policy='omit')",
            "description": "Lẫn 2 giá trị NaN; kỳ vọng tự làm sạch còn n=10, không crash và ghi cảnh báo.",
            "x": x7,
            "y": y7,
            "degree": 1,
            "feature_names": ["x"],
            "nan_policy": "omit",
            "expected_fallbacks": [],
            "forbid_fallbacks": ["huber", "ransac"],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": True,
            "expect_warnings": True,
            "expect_clean_n": 10,
            "is_multivariate": False,
        },
        {
            "regime_id": "R8_small_sample_saturated",
            "title": "R8: Mẫu bão hòa bậc tự do (n=3, bậc 2)",
            "description": "df_resid = 0; kỳ vọng xuất JSON allow_nan=False sạch hoàn toàn và có cảnh báo.",
            "x": x8,
            "y": y8,
            "degree": 2,
            "feature_names": ["x"],
            "nan_policy": "raise",
            "expected_fallbacks": [],
            "forbid_fallbacks": ["huber", "ransac"],
            "compare_degrees": None,
            "expect_selected_degree": None,
            "expect_loocv_finite": False,
            "expect_warnings": True,
            "expect_clean_n": 3,
            "is_multivariate": False,
        },
    ]


# ---------------------------------------------------------------------------
# Giả lập người dùng đa lần thử (Multi-Trial Perturbations)
# ---------------------------------------------------------------------------


def _reorder_prompt_sections(text: str) -> str:
    """Đảo thứ tự các câu hỏi/mục trong văn bản đề bài để kiểm tra độ bền của intake & rubric."""
    lines = [ln for ln in text.splitlines() if ln.strip()]
    header_lines: list[str] = []
    item_lines: list[str] = []
    footer_lines: list[str] = []
    for ln in lines:
        if re.match(r"^(?:Câu|Bài|Question|Problem)\s+\d+", ln.strip(), re.IGNORECASE):
            item_lines.append(ln)
        elif re.match(r"^(?:Tổng\s+điểm|Total)", ln.strip(), re.IGNORECASE):
            footer_lines.append(ln)
        else:
            header_lines.append(ln)
    if len(item_lines) >= 2:
        item_lines = list(reversed(item_lines))
    return "\n".join(header_lines + item_lines + footer_lines) + "\n"


def _add_whitespace_noise(text: str) -> str:
    """Chèn biến thiên khoảng trắng/xuống dòng nhẹ mô phỏng tài liệu sao chép từ PDF hoặc Word."""
    lines = text.splitlines()
    out: list[str] = []
    for idx, ln in enumerate(lines):
        if idx % 2 == 1:
            out.append("  " + re.sub(r"\s+", "  ", ln.strip()))
        else:
            out.append(ln.strip())
    return "\n\n".join(out) + "\n"


def _perturb_math_payload(payload: dict[str, Any], rng: np.random.Generator, inject_nan: bool) -> dict[str, Any]:
    """Biến thiên nhẹ bộ dữ liệu số (nhiễu nhỏ hoặc chèn 1 NaN) để đo độ ổn định tính toán."""
    cloned = copy.deepcopy(payload)
    x_reg = list(cloned.get("x_reg", [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0]))
    y_reg = list(cloned.get("y_reg", [2.1, 4.0, 6.1, 8.0, 10.1, 11.9, 14.1, 16.0]))

    y_arr = np.asarray(y_reg, dtype=float)
    y_scale = max(float(np.std(y_arr)), 1.0)
    jitter = rng.normal(0.0, 0.015 * y_scale, size=y_arr.shape)
    y_perturbed = [round(float(v), 4) for v in (y_arr + jitter)]

    if inject_nan and len(x_reg) >= 6:
        mid_idx = len(x_reg) // 2
        x_reg.insert(mid_idx, float("nan"))
        y_perturbed.insert(mid_idx, float(y_perturbed[mid_idx]))
        cloned["nan_policy"] = "omit"
    else:
        cloned["nan_policy"] = "raise"

    cloned["x_reg"] = x_reg
    cloned["y_reg"] = y_perturbed
    return cloned


def generate_trial_perturbations(
    scenario: dict[str, Any],
    num_trials: int = 5,
    seed: int = 42,
) -> list[dict[str, Any]]:
    """Sinh `K` lần thử giả lập người dùng thật cho một kịch bản học thuật.

    Trial 0 luôn là `baseline`; Trial 1..K-1 xoay vòng các nhiễu thực tế:
    1. `colloquial_compact`: lời nhắc khẩu ngữ gọn tiếng Việt + nhiễu khoảng trắng.
    2. `strict_rubric_reorder`: lời nhắc khắt khe theo rubric + đảo thứ tự câu hỏi.
    3. `numeric_jitter_nan`: nhiễu số liệu thực nghiệm + chèn 1 NaN kiểm tra tự làm sạch.
    4. `citation_style_switch`: đổi chuẩn trích dẫn APA 7 <-> IEEE và yêu cầu đối chiếu song ánh.
    5. `latex_enrichment`: bổ sung công thức LaTeX nâng cao (tích phân, tổng, ma trận) sang OMML.
    """
    k = max(1, int(num_trials))
    sc_id = str(scenario.get("scenario_id", "scenario"))
    # Tạo seed độc lập theo từng kịch bản nhưng tái lập 100% giữa các lần chạy
    sc_hash = int(hashlib.sha256(f"{seed}:{sc_id}".encode("utf-8")).hexdigest()[:8], 16)
    rng = np.random.default_rng(sc_hash)

    base_doc = str(scenario.get("prompt_document", ""))
    base_prompt = str(scenario.get("base_user_prompt", "Hãy soạn tài liệu học thuật chuẩn xác và đầy đủ."))
    base_style = str(scenario.get("citation_style", "apa7")).lower()
    base_latex = list(scenario.get("latex_samples", [r"E = mc^2"]))
    base_math = copy.deepcopy(
        scenario.get(
            "math_payload",
            {
                "kind": "regression",
                "x_reg": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
                "y_reg": [2.2, 4.1, 5.9, 8.1, 10.0, 12.1, 13.9, 16.2],
            },
        )
    )
    expected_genre = str(scenario.get("expected_genre", "auto"))

    # Một số thể loại chỉ cho phép APA 7 trong mandatory_rules.toml (như tiểu luận xã hội),
    # nên chỉ chuyển IEEE khi thể loại hỗ trợ hoặc khi thử nghiệm kịch bản kỹ thuật.
    can_switch_ieee = expected_genre not in ("essay_political_social", "case_study_econ_biz")

    extra_latex_pool = [
        r"\hat{y}_i = \hat{\beta}_0 + \sum_{j=1}^{p} \hat{\beta}_j x_{ij}",
        r"s^2 = \frac{1}{n - p} \sum_{i=1}^{n} (y_i - \hat{y}_i)^2",
        r"\int_{a}^{b} f(x)\,dx \approx \frac{b - a}{2n}\left(f(x_0) + 2\sum_{k=1}^{n-1} f(x_k) + f(x_n)\right)",
        r"A = \begin{pmatrix} 2 & -1 \\ -1 & 2 \end{pmatrix},\quad \lambda_1 = 1,\ \lambda_2 = 3",
    ]

    perturbation_cycle = (
        "colloquial_compact",
        "strict_rubric_reorder",
        "numeric_jitter_nan",
        "citation_style_switch",
        "latex_enrichment",
    )

    trials: list[dict[str, Any]] = []
    for t_idx in range(k):
        if t_idx == 0:
            trials.append(
                {
                    "trial_index": 0,
                    "perturbation": "baseline",
                    "simulated_prompt": base_prompt,
                    "prompt_document": base_doc,
                    "citation_style": base_style,
                    "latex_samples": list(base_latex),
                    "math_payload": copy.deepcopy(base_math),
                    "prose_variant": 0,
                    "reorder_sections": False,
                }
            )
            continue

        mode = perturbation_cycle[(t_idx - 1) % len(perturbation_cycle)]
        doc_text = base_doc
        cit_style = base_style
        latex_list = list(base_latex)
        math_pay = copy.deepcopy(base_math)
        reorder = False

        if mode == "colloquial_compact":
            sim_prompt = (
                f"Làm giúp mình bài {scenario.get('title', sc_id)} gọn đẹp, đúng ý thầy cô, "
                "không văn mẫu dài dòng và không lỗi định dạng Word nhé."
            )
            doc_text = _add_whitespace_noise(base_doc) if base_doc else ""
            math_pay = _perturb_math_payload(base_math, rng, inject_nan=False)
        elif mode == "strict_rubric_reorder":
            sim_prompt = (
                f"Yêu cầu khắt khe: kiểm tra kỹ từng mục rubric cho {scenario.get('title', sc_id)}, "
                "đảm bảo đủ tiêu đề bắt buộc, 0 lỗi pre-flight check_docx và bảng biểu có lặp tiêu đề."
            )
            doc_text = _reorder_prompt_sections(base_doc) if base_doc else ""
            reorder = True
        elif mode == "numeric_jitter_nan":
            sim_prompt = (
                f"Dữ liệu thực nghiệm của {scenario.get('title', sc_id)} vừa cập nhật thêm sai số đo "
                "và có 1 dòng thiếu giá trị NaN; hãy tự làm sạch an toàn, chạy lại hồi quy và cập nhật bảng số liệu."
            )
            math_pay = _perturb_math_payload(base_math, rng, inject_nan=True)
        elif mode == "citation_style_switch":
            if can_switch_ieee:
                cit_style = "ieee" if base_style == "apa7" else "apa7"
            else:
                cit_style = base_style
            style_label = "IEEE" if cit_style == "ieee" else "APA 7"
            sim_prompt = (
                f"Đổi toàn bộ trích dẫn trong bài và danh mục Tài liệu tham khảo sang chuẩn {style_label}, "
                "xác minh mã ISBN/DOI thật và bảo đảm khớp song ánh 1-1 tuyệt đối."
            )
            math_pay = _perturb_math_payload(base_math, rng, inject_nan=False)
        else:  # latex_enrichment
            picked = extra_latex_pool[(t_idx + sc_hash) % len(extra_latex_pool)]
            latex_list = list(base_latex) + [picked]
            sim_prompt = (
                f"Bổ sung thêm biểu thức toán học LaTeX chuyên sâu biên dịch sang Word Equation OMML "
                f"cho {scenario.get('title', sc_id)} và kiểm định cấu trúc cây công thức không lỗi."
            )
            math_pay = _perturb_math_payload(base_math, rng, inject_nan=False)

        trials.append(
            {
                "trial_index": t_idx,
                "perturbation": mode if t_idx <= len(perturbation_cycle) else f"{mode}_r{t_idx}",
                "simulated_prompt": sim_prompt,
                "prompt_document": doc_text,
                "citation_style": cit_style,
                "latex_samples": latex_list,
                "math_payload": math_pay,
                "prose_variant": t_idx,
                "reorder_sections": reorder,
            }
        )

    return trials


__all__ = [
    "IGNORED_DIR_NAMES",
    "SENSITIVE_FILENAME_KEYWORDS",
    "SUPPORTED_EXTENSIONS",
    "anonymize_path_label",
    "build_builtin_scenarios",
    "build_regression_stress_regimes",
    "discover_sample_corpus",
    "generate_trial_perturbations",
    "is_sensitive_filename",
    "redact_pii_text",
]
