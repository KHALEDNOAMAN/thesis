"""
Cơ chế phục hồi lỗi, thao tác nguyên tử trên tệp DOCX, bảo vệ Word COM và Kiểm chứng chéo đa lớp.

Chức năng chính:
- retry_with_backoff / run_with_retry: Thử lại tự động theo hàm mũ có jitter và lưu telemetry.
- atomic_docx_operation: Context manager sao lưu trước khi chỉnh sửa .docx, tự hoàn tác (rollback)
  khi xảy ra ngoại lệ giữa chừng và tự động ghi sang tệp dự phòng `<stem>_Updated.docx` khi gặp
  lỗi khóa tệp PermissionError.
- safe_word_com_call: Bọc thao tác Microsoft Word COM chống lỗi RPC_E_CALL_REJECTED (-2147418111),
  áp đặt giới hạn thời gian chạy (timeout) an toàn và dọn dẹp tệp khóa tạm `~$*`.
- CrossVerifier: Kiểm chứng chéo độc lập cho hệ phương trình tuyến tính, kết quả hồi quy OLS
  (phương trình chuẩn trực giao, đối chiếu LOOCV công thức đóng vs fit lại n lần, phân rã phương sai
  SST = SSR + SSE), chéo hóa ma trận và đối chiếu toàn diện DOCX gốc với PDF đã xuất.
"""
from __future__ import annotations

import functools
import hashlib
import os
import pathlib
import random
import re
import shutil
import tempfile
import threading
import time
import unicodedata
from typing import Any, Callable

import numpy as np
from scipy import linalg

# Mã lỗi HRESULT phổ biến khi Microsoft Word COM đang bận hoặc bị từ chối tạm thời
RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846
RETRYABLE_COM_HRESULTS = (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

# Giữ đồng bộ 100% với audit_pdfs.py để không lọt lỗi field Word hay font CJK fallback
DEFAULT_BAD_TOKENS = (
    "Error!",
    "No table of figures",
    "Bookmark not defined",
    "MSc.",
    "PLACEHOLDER",
    "Lorem ipsum",
    "Tiêu đề",
    "TÊN ĐỀ TÀI",
    "Họ và tên sinh viên",
)

CJK_FALLBACK_PATTERNS = (
    "YuGothic",
    "Yu Gothic",
    "YuMincho",
    "Yu Mincho",
    "MSGothic",
    "MS Gothic",
    "MSMincho",
    "MS Mincho",
    "MSPGothic",
    "MS PGothic",
    "MSPMincho",
    "MS PMincho",
)
_CJK_RE = re.compile("|".join(re.escape(p) for p in CJK_FALLBACK_PATTERNS), re.IGNORECASE)
# Regex không quay lui ăn dấu chấm số thập phân (tránh khớp nhầm "Hình 1.1 mô tả...", "Figure 1.2(a)")
_PDF_CAPTION_LINE_RE = re.compile(
    r"^(Hình|Bảng|Figure|Table)\s+\d+(?:\.\d+)*(?!\d)\s*(?::|\.(?=\s+\S))",
    re.IGNORECASE,
)
_TOF_SECTION_HEADING_RE = re.compile(
    r"^(?:DANH\s+MỤC\s+(?:HÌNH(?:\s+VẼ|\s+ẢNH)?|BẢNG(?:\s+BIỂU)?)"
    r"|LIST\s+OF\s+(?:FIGURES|TABLES))\s*$",
    re.IGNORECASE,
)
_MAJOR_NON_TOF_HEADING_RE = re.compile(
    r"^(?:(?:CHƯƠNG|CHAPTER)\s+\d+\b|MỤC\s+LỤC$|TABLE\s+OF\s+CONTENTS$"
    r"|DANH\s+MỤC\s+(?:CHỮ\s+VIẾT\s+TẮT|TỪ\s+VIẾT\s+TẮT|KÝ\s+HIỆU)\b"
    r"|ABBREVIATIONS$|LIST\s+OF\s+ABBREVIATIONS$"
    r"|TÀI\s+LIỆU\s+THAM\s+KHẢO$|REFERENCES$|PHỤ\s+LỤC\b|APPENDIX\b"
    r"|TÓM\s+TẮT$|ABSTRACT$|LỜI\s+(?:MỞ\s+ĐẦU|CẢM\s+ƠN|CAM\s+ĐOAN)$)",
    re.IGNORECASE,
)
_TOF_DOT_LEADER_RE = re.compile(r"\.{3,}\s*[ivxlcdmIVXLCDM\d]+\s*$")
_DOCX_CAPTION_PREFIX_RE = re.compile(
    r"^(Hình|Bảng|Figure|Table)\b",
    re.IGNORECASE,
)
_DOCX_SKIP_STYLE_PREFIXES = (
    "toc",
    "table of figures",
    "tableoffigures",
    "tof",
    "danh mục",
)
_HEADING1_STYLE_RE = re.compile(r"^Heading\s*1$", re.IGNORECASE)


def _normalize_text(text: str) -> str:
    """Chuẩn hóa Unicode NFC và gom khoảng trắng để đối chiếu tiếng Việt giữa DOCX và PDF ổn định."""
    nfc = unicodedata.normalize("NFC", text or "")
    return re.sub(r"\s+", " ", nfc).strip()


def _sha256_file(path: str) -> str:
    """Tính mã băm SHA-256 của tệp để phát hiện thay đổi nội dung chính xác."""
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def run_with_retry(
    fn: Callable[..., Any],
    *args: Any,
    max_attempts: int = 3,
    base_delay: float = 0.6,
    max_delay: float = 8.0,
    jitter: float = 0.2,
    retry_exceptions: tuple[type[BaseException], ...] = (Exception,),
    on_retry: Callable[[int, BaseException, float], Any] | None = None,
    return_telemetry: bool = False,
    **kwargs: Any,
) -> Any:
    """Thực thi một hàm với cơ chế thử lại lùi theo hàm mũ (exponential backoff + jitter).

    Tham số `return_telemetry=True` trả về bộ `(result, telemetry)` để ghi log kiểm thử/vận hành.
    """
    if max_attempts < 1:
        raise ValueError("max_attempts phải >= 1.")
    if base_delay < 0 or max_delay < 0 or jitter < 0:
        raise ValueError("base_delay, max_delay và jitter phải >= 0.")

    start_ts = time.monotonic()
    telemetry: dict[str, Any] = {
        "attempts": 0,
        "max_attempts": int(max_attempts),
        "succeeded": False,
        "elapsed_seconds": 0.0,
        "delays": [],
        "errors": [],
    }

    last_exc: BaseException | None = None
    for attempt in range(1, max_attempts + 1):
        telemetry["attempts"] = attempt
        try:
            result = fn(*args, **kwargs)
            telemetry["succeeded"] = True
            telemetry["elapsed_seconds"] = time.monotonic() - start_ts
            return (result, telemetry) if return_telemetry else result
        except retry_exceptions as exc:
            last_exc = exc
            telemetry["errors"].append(
                {
                    "attempt": attempt,
                    "error_type": type(exc).__name__,
                    "message": str(exc),
                }
            )
            if attempt >= max_attempts:
                telemetry["elapsed_seconds"] = time.monotonic() - start_ts
                raise

            raw_delay = min(max_delay, base_delay * (2 ** (attempt - 1)))
            if jitter > 0.0 and raw_delay > 0.0:
                delay = max(0.0, min(max_delay, raw_delay * (1.0 + random.uniform(-jitter, jitter))))
            else:
                delay = raw_delay

            telemetry["delays"].append(float(delay))
            if on_retry is not None:
                on_retry(attempt, exc, float(delay))
            if delay > 0.0:
                time.sleep(delay)

    assert last_exc is not None
    raise last_exc


def retry_with_backoff(
    max_attempts: int = 3,
    base_delay: float = 0.6,
    max_delay: float = 8.0,
    jitter: float = 0.2,
    retry_exceptions: tuple[type[BaseException], ...] = (Exception,),
    on_retry: Callable[[int, BaseException, float], Any] | None = None,
) -> Callable[[Callable[..., Any]], Callable[..., Any]]:
    """Decorator bọc hàm với chiến lược thử lại exponential backoff có jitter và lưu `.last_telemetry`."""
    if max_attempts < 1:
        raise ValueError("max_attempts phải >= 1.")

    def decorator(func: Callable[..., Any]) -> Callable[..., Any]:
        @functools.wraps(func)
        def wrapper(*args: Any, **kwargs: Any) -> Any:
            start_ts = time.monotonic()
            telemetry: dict[str, Any] = {
                "function": func.__name__,
                "attempts": 0,
                "max_attempts": int(max_attempts),
                "succeeded": False,
                "elapsed_seconds": 0.0,
                "delays": [],
                "errors": [],
            }
            wrapper.last_telemetry = telemetry  # type: ignore[attr-defined]

            for attempt in range(1, max_attempts + 1):
                telemetry["attempts"] = attempt
                try:
                    result = func(*args, **kwargs)
                    telemetry["succeeded"] = True
                    telemetry["elapsed_seconds"] = time.monotonic() - start_ts
                    return result
                except retry_exceptions as exc:
                    telemetry["errors"].append(
                        {
                            "attempt": attempt,
                            "error_type": type(exc).__name__,
                            "message": str(exc),
                        }
                    )
                    if attempt >= max_attempts:
                        telemetry["elapsed_seconds"] = time.monotonic() - start_ts
                        raise
                    raw_delay = min(max_delay, base_delay * (2 ** (attempt - 1)))
                    if jitter > 0.0 and raw_delay > 0.0:
                        delay = max(
                            0.0,
                            min(max_delay, raw_delay * (1.0 + random.uniform(-jitter, jitter))),
                        )
                    else:
                        delay = raw_delay
                    telemetry["delays"].append(float(delay))
                    if on_retry is not None:
                        on_retry(attempt, exc, float(delay))
                    if delay > 0.0:
                        time.sleep(delay)

            raise RuntimeError("Không đạt được trạng thái kết thúc hợp lệ trong retry_with_backoff.")

        wrapper.last_telemetry = {}  # type: ignore[attr-defined]
        return wrapper

    return decorator


class AtomicDocxPath(str):
    """Chuỗi đường dẫn thao tác tạm (tương thích 100% với str) kèm trạng thái ghi cuối cùng."""

    def __new__(cls, stage_path: str, original_path: str) -> "AtomicDocxPath":
        obj = super().__new__(cls, stage_path)
        obj.original_path = original_path
        obj.final_path = original_path
        obj.fallback_used = False
        obj.rolled_back = False
        return obj


class atomic_docx_operation:
    """Context manager đảm bảo ghi tệp .docx an toàn nguyên tử, tự rollback và dự phòng khi bị khóa.

    Cơ chế bảo vệ 2 lớp:
    1. Chụp bản sao sao lưu của tệp đích (nếu tồn tại) và tạo vùng thao tác tạm (staging) trong
       thư mục tạm để tránh làm hỏng tệp gốc giữa chừng khi phát sinh ngoại lệ.
    2. Khi thoát khối `with` không có lỗi, ghi thay thế tệp đích bằng thao tác nguyên tử `os.replace`;
       nếu gặp `PermissionError` (do tệp đang mở trong Microsoft Word hoặc chỉ đọc), tự động lưu
       sang `<stem><fallback_suffix>.docx` thay vì làm sập tiến trình.
    """

    def __init__(self, docx_path: str | os.PathLike[str], fallback_suffix: str = "_Updated") -> None:
        self.docx_path = os.path.abspath(os.fspath(docx_path))
        self.fallback_suffix = fallback_suffix
        self.final_path = self.docx_path
        self.fallback_used = False
        self.rolled_back = False
        self._tmpdir: tempfile.TemporaryDirectory[str] | None = None
        self._backup_path: str | None = None
        self._stage_path: str | None = None
        self._existed_before = False
        self._orig_hash: str | None = None
        self._handle: AtomicDocxPath | None = None

    def _build_fallback_path(self, index: int = 0) -> str:
        p = pathlib.Path(self.docx_path)
        suffix_ext = p.suffix or ".docx"
        tag = self.fallback_suffix if index == 0 else f"{self.fallback_suffix}_{index + 1}"
        return str(p.with_name(f"{p.stem}{tag}{suffix_ext}"))

    def __enter__(self) -> AtomicDocxPath:
        self._tmpdir = tempfile.TemporaryDirectory(prefix="atomic_docx_")
        base_name = os.path.basename(self.docx_path) or "document.docx"
        self._stage_path = os.path.join(self._tmpdir.name, f"stage_{base_name}")
        self._backup_path = os.path.join(self._tmpdir.name, f"backup_{base_name}")

        self._existed_before = os.path.isfile(self.docx_path)
        if self._existed_before:
            shutil.copy2(self.docx_path, self._backup_path)
            shutil.copy2(self.docx_path, self._stage_path)
            self._orig_hash = _sha256_file(self._backup_path)

        self._handle = AtomicDocxPath(self._stage_path, self.docx_path)
        return self._handle

    def _restore_backup(self) -> None:
        """Khôi phục tệp gốc từ bản sao lưu khi có ngoại lệ giữa chừng."""
        if self._existed_before and self._backup_path and os.path.isfile(self._backup_path):
            needs_restore = (
                not os.path.isfile(self.docx_path)
                or _sha256_file(self.docx_path) != self._orig_hash
            )
            if needs_restore:
                shutil.copy2(self._backup_path, self.docx_path)
        elif not self._existed_before and os.path.isfile(self.docx_path):
            try:
                os.remove(self.docx_path)
            except OSError:
                pass

        self.rolled_back = True
        if self._handle is not None:
            self._handle.rolled_back = True

    def _commit_stage(self) -> None:
        """Ghi kết quả từ tệp tạm sang tệp đích hoặc chuyển sang đường dẫn dự phòng nếu bị khóa."""
        assert self._stage_path is not None
        if not os.path.isfile(self._stage_path):
            return

        stage_changed = (
            not self._existed_before
            or self._orig_hash is None
            or _sha256_file(self._stage_path) != self._orig_hash
        )
        if not stage_changed:
            # Người gọi có thể đã thao tác trực tiếp trên docx_path mà không sửa tệp staging
            self.final_path = self.docx_path
            return

        target_dir = os.path.dirname(self.docx_path) or "."
        os.makedirs(target_dir, exist_ok=True)
        tmp_commit = os.path.join(
            target_dir,
            f".tmp_commit_{os.getpid()}_{random.randint(10000, 99999)}_{os.path.basename(self.docx_path)}",
        )

        try:
            shutil.copy2(self._stage_path, tmp_commit)
            os.replace(tmp_commit, self.docx_path)
            self.final_path = self.docx_path
            self.fallback_used = False
        except PermissionError:
            if os.path.isfile(tmp_commit):
                try:
                    os.remove(tmp_commit)
                except OSError:
                    pass
            # Đích bị khóa (ví dụ đang mở trong Word) -> lưu sang đường dẫn dự phòng <stem>_Updated.docx
            saved_fallback: str | None = None
            last_perm_err: PermissionError | None = None
            for idx in range(10):
                candidate = self._build_fallback_path(idx)
                try:
                    shutil.copy2(self._stage_path, candidate)
                    saved_fallback = candidate
                    break
                except PermissionError as perm_err:
                    last_perm_err = perm_err
            if saved_fallback is None:
                assert last_perm_err is not None
                raise last_perm_err
            self.final_path = saved_fallback
            self.fallback_used = True
        finally:
            if os.path.isfile(tmp_commit):
                try:
                    os.remove(tmp_commit)
                except OSError:
                    pass

        if self._handle is not None:
            self._handle.final_path = self.final_path
            self._handle.fallback_used = self.fallback_used

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> bool:
        try:
            if exc_type is not None:
                self._restore_backup()
            else:
                self._commit_stage()
        finally:
            if self._tmpdir is not None:
                self._tmpdir.cleanup()
                self._tmpdir = None
        return False


def cleanup_word_lock_files(directory: str | os.PathLike[str]) -> list[str]:
    """Dọn các tệp khóa tạm `~$*` do Microsoft Word để lại sau khi treo hoặc thoát đột ngột."""
    removed: list[str] = []
    dir_path = pathlib.Path(directory)
    if not dir_path.is_dir():
        return removed

    for entry in dir_path.iterdir():
        if entry.is_file() and entry.name.startswith("~$"):
            try:
                entry.unlink()
                removed.append(entry.name)
            except OSError:
                # Tệp khóa đang được tiến trình Word khác giữ hợp lệ -> bỏ qua an toàn
                pass
    return removed


def _is_retryable_com_error(exc: BaseException) -> bool:
    """Nhận diện lỗi COM tạm thời (RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER)."""
    hresult = getattr(exc, "hresult", None)
    if hresult in RETRYABLE_COM_HRESULTS:
        return True
    if exc.args and isinstance(exc.args[0], int) and exc.args[0] in RETRYABLE_COM_HRESULTS:
        return True
    msg = str(exc)
    return any(
        token in msg
        for token in (
            "-2147418111",
            "-2147417846",
            "0x80010001",
            "0x8001010A",
            "RPC_E_CALL_REJECTED",
            "Call was rejected by callee",
        )
    )


def safe_word_com_call(
    fn: Callable[[], Any],
    timeout_seconds: int = 120,
    max_attempts: int = 2,
    cleanup_dir: str | None = None,
) -> Any:
    """Bọc lời gọi Word COM chống RPC_E_CALL_REJECTED (-2147418111), giới hạn timeout và dọn `~$*`."""
    if max_attempts < 1:
        raise ValueError("max_attempts phải >= 1.")
    if timeout_seconds <= 0:
        raise ValueError("timeout_seconds phải > 0.")

    def _run_once_with_timeout() -> Any:
        box: dict[str, Any] = {"value": None, "error": None, "done": False}

        def _worker() -> None:
            com_initialized = False
            try:
                try:
                    import pythoncom  # type: ignore[import-not-found]

                    pythoncom.CoInitialize()
                    com_initialized = True
                except Exception:
                    pass
                box["value"] = fn()
            except BaseException as exc:
                box["error"] = exc
            finally:
                box["done"] = True
                if com_initialized:
                    try:
                        import pythoncom  # type: ignore[import-not-found]

                        pythoncom.CoUninitialize()
                    except Exception:
                        pass

        thread = threading.Thread(target=_worker, daemon=True)
        thread.start()
        thread.join(timeout=timeout_seconds)
        if thread.is_alive() or not box["done"]:
            raise TimeoutError(
                f"Thao tác Word COM vượt quá thời gian chờ {timeout_seconds} giây."
            )
        if box["error"] is not None:
            raise box["error"]
        return box["value"]

    try:
        last_exc: BaseException | None = None
        for attempt in range(1, max_attempts + 1):
            try:
                return _run_once_with_timeout()
            except BaseException as exc:
                last_exc = exc
                if _is_retryable_com_error(exc) and attempt < max_attempts:
                    if cleanup_dir:
                        cleanup_word_lock_files(cleanup_dir)
                    time.sleep(min(3.0, 0.8 * attempt))
                    continue
                raise
        assert last_exc is not None
        raise last_exc
    finally:
        if cleanup_dir:
            cleanup_word_lock_files(cleanup_dir)


class CrossVerifier:
    """Bộ kiểm chứng chéo độc lập cho toán học tuyến tính, hồi quy và đầu ra DOCX ↔ PDF."""

    @staticmethod
    def verify_linear_system(A: Any, b: Any, x: Any, tol: float = 1e-8) -> dict[str, Any]:
        """Kiểm chứng nghiệm hệ Ax = b theo chuẩn vô cùng ||Ax - b||_inf và hạng ma trận mở rộng."""
        A_arr = np.asarray(A, dtype=float)
        b_arr = np.asarray(b, dtype=float).ravel()
        x_arr = np.asarray(x, dtype=float).ravel()

        if A_arr.ndim != 2:
            raise ValueError(f"Ma trận A phải là mảng 2 chiều, nhận ndim={A_arr.ndim}.")
        if A_arr.shape[0] != b_arr.shape[0] or A_arr.shape[1] != x_arr.shape[0]:
            raise ValueError(
                f"Kích thước không khớp: A={A_arr.shape}, b={b_arr.shape}, x={x_arr.shape}."
            )

        residual = A_arr @ x_arr - b_arr
        residual_inf = float(np.max(np.abs(residual))) if residual.size else 0.0
        residual_l2 = float(np.linalg.norm(residual))

        rank_a = int(np.linalg.matrix_rank(A_arr))
        aug = np.column_stack([A_arr, b_arr])
        rank_aug = int(np.linalg.matrix_rank(aug))
        is_consistent = rank_a == rank_aug
        has_unique_solution = is_consistent and (rank_a == A_arr.shape[1])

        errors: list[str] = []
        if not is_consistent:
            errors.append(
                f"Hệ phương trình vô nghiệm theo định lý Rouché-Capelli: rank(A)={rank_a} != rank([A|b])={rank_aug}."
            )
        if residual_inf > tol:
            errors.append(
                f"Sai số dư chuẩn vô cùng ||Ax - b||_inf = {residual_inf:.3e} vượt ngưỡng tol={tol:.3e}."
            )

        return {
            "passed": len(errors) == 0,
            "residual_inf_norm": residual_inf,
            "residual_l2_norm": residual_l2,
            "tolerance": float(tol),
            "rank_A": rank_a,
            "rank_augmented": rank_aug,
            "is_consistent": is_consistent,
            "has_unique_solution": has_unique_solution,
            "shape": [int(A_arr.shape[0]), int(A_arr.shape[1])],
            "errors": errors,
        }

    @staticmethod
    def verify_regression_fit(result: Any, tol: float = 1e-6) -> dict[str, Any]:
        """Kiểm chứng chéo 3 lớp độc lập cho kết quả hồi quy OLS.

        1. Điều kiện trực giao phương trình chuẩn: ||X^T (X beta - y)||_inf < tol.
        2. Đối chiếu LOOCV công thức đóng qua ma trận Hat với phép fit lại rời từng điểm n lần (< 1e-8).
        3. Kiểm tra đồng nhất thức phân rã phương sai ANOVA: SST = SSR + SSE.
        """
        X = np.asarray(result.design_matrix, dtype=float)
        y = np.asarray(result.y_raw, dtype=float).ravel()
        beta = np.asarray(result.coefficients, dtype=float).ravel()
        n, p = X.shape

        errors: list[str] = []

        # Lớp 1: Điều kiện trực giao X^T (X beta - y) = 0
        grad = X.T @ (X @ beta - y)
        normal_eq_inf = float(np.max(np.abs(grad))) if grad.size else 0.0
        normal_eq_ok = normal_eq_inf <= tol
        if not normal_eq_ok:
            errors.append(
                f"Phương trình chuẩn không thỏa trực giao: ||X^T(X*beta - y)||_inf = {normal_eq_inf:.3e} > {tol:.3e}."
            )

        # Lớp 2: Đối chiếu LOOCV công thức đóng Hat-matrix với phép fit lại n lần độc lập (brute-force)
        leverage = np.asarray(result.diagnostics["leverage"], dtype=float)
        residuals = y - X @ beta
        valid_mask = (1.0 - leverage) > 1e-12
        loocv_tol = 1e-8

        if np.all(valid_mask) and n > p:
            e_closed = residuals / (1.0 - leverage)
            e_brute = np.zeros(n, dtype=float)
            for i in range(n):
                mask = np.ones(n, dtype=bool)
                mask[i] = False
                beta_loo, _, _, _ = linalg.lstsq(X[mask], y[mask])
                e_brute[i] = float(y[i] - X[i] @ beta_loo)

            brute_press = float(np.sum(e_brute ** 2))
            brute_rmse = float(np.sqrt(brute_press / n))
            closed_press = float(result.cv_metrics["press"])
            closed_rmse = float(result.cv_metrics["loocv_rmse"])

            loocv_max_diff = float(np.max(np.abs(e_brute - e_closed)))
            loocv_press_diff = float(abs(brute_press - closed_press))
            loocv_rmse_diff = float(abs(brute_rmse - closed_rmse))
            press_tol = max(loocv_tol, loocv_tol * max(1.0, brute_press))
            loocv_ok = (
                loocv_max_diff < loocv_tol
                and loocv_rmse_diff < loocv_tol
                and loocv_press_diff < press_tol
            )
            if not loocv_ok:
                errors.append(
                    f"LOOCV ma trận Hat lệch so với fit lại n lần: max|e_diff|={loocv_max_diff:.3e}, "
                    f"|RMSE_diff|={loocv_rmse_diff:.3e}, |PRESS_diff|={loocv_press_diff:.3e}."
                )
        else:
            loocv_max_diff = 0.0
            loocv_press_diff = 0.0
            loocv_rmse_diff = 0.0
            loocv_ok = False
            errors.append(
                "Không thể kiểm chứng brute-force LOOCV vì có điểm đòn bẩy h_ii = 1 hoặc n <= p."
            )

        # Lớp 3: Phân rã tổng bình phương SST = SSR + SSE
        anova_diff = float(abs(result.sst - (result.ssr + result.sse)))
        anova_tol = max(tol, tol * max(1.0, abs(result.sst)))
        anova_ok = anova_diff <= anova_tol
        if not anova_ok:
            errors.append(
                f"Đồng nhất thức SST = SSR + SSE bị lệch {anova_diff:.3e} > {anova_tol:.3e}."
            )

        return {
            "passed": bool(normal_eq_ok and loocv_ok and anova_ok),
            "normal_eq_inf_norm": normal_eq_inf,
            "loocv_max_diff": loocv_max_diff,
            "loocv_press_diff": loocv_press_diff,
            "loocv_rmse_diff": loocv_rmse_diff,
            "anova_diff": anova_diff,
            "checks": {
                "normal_equation": {
                    "passed": normal_eq_ok,
                    "inf_norm": normal_eq_inf,
                    "tolerance": float(tol),
                },
                "loocv_equivalence": {
                    "passed": loocv_ok,
                    "max_residual_diff": loocv_max_diff,
                    "rmse_diff": loocv_rmse_diff,
                    "press_diff": loocv_press_diff,
                    "tolerance": loocv_tol,
                },
                "anova_identity": {
                    "passed": anova_ok,
                    "sst": float(result.sst),
                    "ssr_plus_sse": float(result.ssr + result.sse),
                    "abs_diff": anova_diff,
                    "tolerance": anova_tol,
                },
            },
            "errors": errors,
        }

    @staticmethod
    def verify_matrix_decomposition(A: Any, P: Any, D: Any, tol: float = 1e-8) -> dict[str, Any]:
        """Kiểm chứng chéo phân rã chéo hóa A = P D P^{-1} qua ||P D - A P||_inf và |det(P)|."""
        A_arr = np.asarray(A)
        P_arr = np.asarray(P)
        D_arr = np.asarray(D)
        if np.iscomplexobj(A_arr) or np.iscomplexobj(P_arr) or np.iscomplexobj(D_arr):
            A_arr = A_arr.astype(complex)
            P_arr = P_arr.astype(complex)
            D_arr = D_arr.astype(complex)
        else:
            A_arr = A_arr.astype(float)
            P_arr = P_arr.astype(float)
            D_arr = D_arr.astype(float)

        if A_arr.ndim != 2 or A_arr.shape[0] != A_arr.shape[1]:
            raise ValueError(f"Ma trận A phải là ma trận vuông, nhận shape={A_arr.shape}.")
        if P_arr.shape != A_arr.shape or D_arr.shape != A_arr.shape:
            raise ValueError(
                f"Kích thước A={A_arr.shape}, P={P_arr.shape}, D={D_arr.shape} không đồng nhất."
            )

        diff = P_arr @ D_arr - A_arr @ P_arr
        residual_inf = float(np.max(np.abs(diff))) if diff.size else 0.0
        abs_det_p = float(abs(np.linalg.det(P_arr)))
        is_invertible = abs_det_p > tol
        off_diag = D_arr - np.diag(np.diag(D_arr))
        off_diag_inf = float(np.max(np.abs(off_diag))) if off_diag.size else 0.0
        is_diagonal = off_diag_inf <= tol

        errors: list[str] = []
        if residual_inf > tol:
            errors.append(
                f"Sai số chéo hóa ||P*D - A*P||_inf = {residual_inf:.3e} vượt ngưỡng tol={tol:.3e}."
            )
        if not is_invertible:
            errors.append(
                f"Ma trận vector riêng P suy biến hoặc gần suy biến: |det(P)| = {abs_det_p:.3e} <= {tol:.3e}."
            )

        return {
            "passed": len(errors) == 0,
            "residual_inf_norm": residual_inf,
            "abs_det_P": abs_det_p,
            "is_invertible": is_invertible,
            "is_diagonal": is_diagonal,
            "off_diagonal_inf_norm": off_diag_inf,
            "tolerance": float(tol),
            "errors": errors,
        }

    @staticmethod
    def verify_docx_vs_pdf(
        docx_path: str,
        pdf_path: str,
        bad_tokens: tuple[str, ...] | list[str] | None = None,
    ) -> dict[str, Any]:
        """Đối chiếu chéo tệp DOCX gốc với PDF đã xuất (số trang, Heading 1, Caption, /Author, font)."""
        import docx
        import fitz

        abs_docx = os.path.abspath(docx_path)
        abs_pdf = os.path.abspath(pdf_path)
        if not os.path.isfile(abs_docx):
            raise FileNotFoundError(f"Không tìm thấy tệp DOCX: {abs_docx}")
        if not os.path.isfile(abs_pdf):
            raise FileNotFoundError(f"Không tìm thấy tệp PDF: {abs_pdf}")

        tokens = list(DEFAULT_BAD_TOKENS if bad_tokens is None else bad_tokens)

        # 1. Đọc cấu trúc gốc từ DOCX
        wdoc = docx.Document(abs_docx)
        docx_author = _normalize_text(wdoc.core_properties.author or "")
        docx_heading1: list[str] = []
        docx_dynamic_captions: list[str] = []

        for p in wdoc.paragraphs:
            p_el = p._element
            pPr = p_el.find(f"{W}pPr")
            pStyle_el = pPr.find(f"{W}pStyle") if pPr is not None else None
            style_val = pStyle_el.get(f"{W}val", "") if pStyle_el is not None else ""
            style_name = p.style.name if p.style is not None else ""
            raw_xml_txt = "".join(t.text or "" for t in p_el.findall(f".//{W}t"))
            txt = _normalize_text(raw_xml_txt or p.text)
            if not txt:
                continue

            if _HEADING1_STYLE_RE.match(style_name) or _HEADING1_STYLE_RE.match(style_val):
                docx_heading1.append(txt)

            # Bỏ qua mọi đoạn thuộc style mục lục / danh mục hình-bảng để tránh đếm nhầm trên phía DOCX
            style_name_low = _normalize_text(style_name).lower()
            style_val_low = _normalize_text(style_val).lower()
            is_toc_or_tof_style = any(
                style_name_low.startswith(pref) or style_val_low.startswith(pref)
                for pref in _DOCX_SKIP_STYLE_PREFIXES
            )
            if is_toc_or_tof_style:
                continue

            # Kiểm tra Caption động có chứa trường SEQ trong XML
            is_cap_style = style_name_low == "caption" or style_val_low == "caption"
            is_cap_prefix = bool(_DOCX_CAPTION_PREFIX_RE.match(txt))
            if is_cap_style or is_cap_prefix:
                instr_blobs: list[str] = []
                for fld in p_el.findall(f".//{W}fldSimple"):
                    instr_blobs.append(fld.get(f"{W}instr", ""))
                for instr in p_el.findall(f".//{W}instrText"):
                    instr_blobs.append(instr.text or "")
                joined_instr = " ".join(instr_blobs).upper()
                if "SEQ" in joined_instr:
                    docx_dynamic_captions.append(txt)

        # Chuẩn bị tập tiêu đề Heading 1 không phải mục lục hình/bảng để nhận diện điểm thoát vùng TOF
        non_tof_h1_low = {
            h1.lower() for h1 in docx_heading1 if not _TOF_SECTION_HEADING_RE.match(h1)
        }

        # 2. Đọc và quét toàn diện PDF bằng PyMuPDF
        pdf_doc = fitz.open(abs_pdf)
        try:
            page_count = len(pdf_doc)
            meta = pdf_doc.metadata or {}
            pdf_author = _normalize_text(meta.get("author") or "")

            all_fonts: set[str] = set()
            cjk_font_hits: list[tuple[int, str]] = []
            bad_token_hits: list[tuple[int, str]] = []
            pdf_rendered_captions: list[str] = []
            page_texts: list[str] = []

            for idx, page in enumerate(pdf_doc):
                page_no = idx + 1
                for font_info in page.get_fonts(full=True):
                    font_name = font_info[3] or ""
                    if font_name:
                        all_fonts.add(font_name)
                        if _CJK_RE.search(font_name):
                            cjk_font_hits.append((page_no, font_name))

                raw_txt = page.get_text("text") or ""
                page_texts.append(_normalize_text(raw_txt))
                txt_low = raw_txt.lower()
                for tok in tokens:
                    if tok.lower() in txt_low:
                        bad_token_hits.append((page_no, tok))

                norm_lines = [_normalize_text(rl) for rl in raw_txt.splitlines()]
                lines = [ln for ln in norm_lines if ln]
                in_tof_section = False

                for k, line in enumerate(lines):
                    # (a) Bỏ qua toàn bộ mục nằm dưới tiêu đề Danh mục Hình/Bảng (TOF/LOT) đến khi sang mục lớn mới
                    if _TOF_SECTION_HEADING_RE.match(line):
                        in_tof_section = True
                        continue
                    if in_tof_section:
                        if _MAJOR_NON_TOF_HEADING_RE.match(line) or line.lower() in non_tof_h1_low:
                            in_tof_section = False
                        else:
                            continue

                    if not _PDF_CAPTION_LINE_RE.match(line):
                        continue

                    # (b) Bỏ qua mục TOF/LOT có dấu chấm dẫn ở chính dòng này hoặc bị gãy xuống 1–2 dòng tiếp theo
                    if re.search(r"\.{3,}", line) or _TOF_DOT_LEADER_RE.search(line):
                        continue
                    is_wrapped_tof = False
                    for nxt_idx in range(k + 1, min(len(lines), k + 3)):
                        nxt_line = lines[nxt_idx]
                        if _PDF_CAPTION_LINE_RE.match(nxt_line):
                            break
                        if _TOF_DOT_LEADER_RE.search(nxt_line):
                            is_wrapped_tof = True
                            break
                    if is_wrapped_tof:
                        continue

                    pdf_rendered_captions.append(line)
        finally:
            pdf_doc.close()

        full_pdf_text_low = " ".join(page_texts).lower()

        # 3. Đối chiếu Heading 1
        matched_headings: list[str] = []
        missing_headings: list[str] = []
        for h1 in docx_heading1:
            h1_low = h1.lower()
            # Cho phép khớp cả tiêu đề đầy đủ lẫn phần sau tiền tố đánh số chương
            stripped_prefix = re.sub(
                r"^(?:chương|chapter)\s+\d+\s*[.:-]?\s*",
                "",
                h1_low,
                flags=re.IGNORECASE,
            ).strip()
            if h1_low in full_pdf_text_low or (stripped_prefix and stripped_prefix in full_pdf_text_low):
                matched_headings.append(h1)
            else:
                missing_headings.append(h1)

        # 4. Đối chiếu /Author và đếm Caption
        errors: list[str] = []
        warnings_list: list[str] = []

        if page_count <= 0:
            errors.append("PDF đầu ra có 0 trang.")

        if docx_author:
            author_match = docx_author.lower() == pdf_author.lower()
            if not author_match:
                errors.append(
                    f"Siêu dữ liệu /Author không khớp: DOCX={docx_author!r}, PDF={pdf_author!r}."
                )
        else:
            author_match = True
            if not pdf_author:
                warnings_list.append("Trường /Author đang để trống ở cả DOCX và PDF.")

        if missing_headings:
            errors.append(
                f"Có {len(missing_headings)} tiêu đề Heading 1 từ DOCX không tìm thấy trong PDF: {missing_headings}"
            )

        docx_cap_count = len(docx_dynamic_captions)
        pdf_cap_count = len(pdf_rendered_captions)
        caption_match = docx_cap_count == pdf_cap_count
        if not caption_match:
            errors.append(
                f"Số lượng Caption không khớp: DOCX có {docx_cap_count} Caption động, "
                f"PDF hiển thị {pdf_cap_count} Caption."
            )

        if bad_token_hits:
            errors.append(f"Phát hiện {len(bad_token_hits)} chuỗi lỗi/placeholder trong PDF: {bad_token_hits}")

        if cjk_font_hits:
            errors.append(f"Phát hiện {len(cjk_font_hits)} font CJK fallback trong PDF: {cjk_font_hits}")

        return {
            "passed": len(errors) == 0,
            "page_count": page_count,
            "docx_author": docx_author,
            "pdf_author": pdf_author,
            "author_match": author_match,
            "docx_heading1": docx_heading1,
            "matched_headings": matched_headings,
            "missing_headings": missing_headings,
            "docx_dynamic_captions": docx_cap_count,
            "pdf_rendered_captions": pdf_cap_count,
            "caption_match": caption_match,
            "bad_token_hits": bad_token_hits,
            "cjk_font_hits": cjk_font_hits,
            "fonts": sorted(all_fonts),
            "errors": errors,
            "warnings": warnings_list,
        }


__all__ = [
    "AtomicDocxPath",
    "CJK_FALLBACK_PATTERNS",
    "CrossVerifier",
    "DEFAULT_BAD_TOKENS",
    "RETRYABLE_COM_HRESULTS",
    "RPC_E_CALL_REJECTED",
    "RPC_E_SERVERCALL_RETRYLATER",
    "atomic_docx_operation",
    "cleanup_word_lock_files",
    "retry_with_backoff",
    "run_with_retry",
    "safe_word_com_call",
]
