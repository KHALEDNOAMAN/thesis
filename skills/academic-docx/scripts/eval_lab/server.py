"""Máy chủ tương tác và bộ kết xuất HTML độc lập cho bàn làm việc kiểm định Thesis.

Cung cấp:
- render_standalone_dashboard(summary_dict): gộp HTML/CSS/JS và dữ liệu JSON an toàn
  thành một tệp dashboard.html tự chứa, mở ngoại tuyến không cần máy chủ.
- create_server(host, port, run_dir): máy chủ HTTP đa luồng phục vụ giao diện 4 tab,
  ảnh biểu đồ, API kiểm định trực tiếp và lịch sử phiên chạy.
- Giao diện dòng lệnh: python scripts/eval_lab/server.py [--host ...] [--port ...] [--run-dir ...]
"""

from __future__ import annotations

import argparse
import datetime as _dt
import inspect
import json
import math
import mimetypes
import re
import shutil
import sys
import threading
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlsplit

WEB_DIR = Path(__file__).resolve().parent / "web"
SCRIPTS_ROOT = Path(__file__).resolve().parent.parent

# Chỉ chấp nhận tên tệp / mã phiên gồm chữ, số, dấu gạch ngang, gạch dưới, dấu chấm;
# không cho phép dấu chấm ở đầu để chặn '..' và tệp ẩn.
_SAFE_SEGMENT_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$")
_MAX_BODY_BYTES = 1_048_576  # Giới hạn 1 MB cho payload JSON của POST /api/run

_STYLE_LINK_RE = re.compile(
    r'<link\s+rel=["\']stylesheet["\']\s+href=["\'](?:\.?/)?styles\.css["\']\s*/?>',
    re.IGNORECASE,
)
_APP_SCRIPT_RE = re.compile(
    r'<script\s+src=["\'](?:\.?/)?app\.js["\'](?:\s+defer)?\s*></script>',
    re.IGNORECASE,
)

_CHART_MIME_TYPES = {
    ".png": "image/png",
    ".svg": "image/svg+xml; charset=utf-8",
    ".webp": "image/webp",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".json": "application/json; charset=utf-8",
}


def _sanitize_for_json(value: Any) -> Any:
    """Làm sạch đệ quy NaN/Inf và Path để bảo đảm json.dumps(..., allow_nan=False) luôn an toàn."""
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    if isinstance(value, (int, str)):
        return value
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, dict):
        return {str(k): _sanitize_for_json(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_sanitize_for_json(item) for item in value]
    # Hỗ trợ kiểu số của numpy mà không cần ép phụ thuộc numpy trong server.py
    if hasattr(value, "item") and callable(value.item):
        try:
            return _sanitize_for_json(value.item())
        except Exception:
            return str(value)
    return str(value)


def _json_dumps_safe(data: Any) -> str:
    """Tuần tự hóa JSON chuẩn nghiêm ngặt (không chứa NaN/Inf)."""
    cleaned = _sanitize_for_json(data)
    return json.dumps(cleaned, ensure_ascii=False, allow_nan=False)


def _escape_json_for_inline_script(json_text: str) -> str:
    """Thoát các chuỗi có thể phá thẻ <script> khi nhúng JSON trực tiếp vào HTML.

    Vì sao cần bước này: dữ liệu câu lệnh giả lập hoặc cảnh báo có thể chứa chuỗi
    '</script>' hoặc '<!--'; thoát '<', '>', '&' và U+2028/U+2029 giữ hợp lệ 100% cú pháp JS.
    """
    return (
        json_text.replace("&", "\\u0026")
        .replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def _escape_closing_tag(source: str, tag_name: str) -> str:
    """Ngăn chuỗi đóng thẻ nội tuyến như </style> hoặc </script> cắt ngang khối nhúng."""
    return re.sub(
        rf"</({re.escape(tag_name)})",
        r"<\/\1",
        source,
        flags=re.IGNORECASE,
    )


def _load_eval_cli() -> Any:
    """Nạp lười module eval_lab.cli để tránh vòng lặp import và giữ server khởi động nhanh."""
    scripts_str = str(SCRIPTS_ROOT)
    if scripts_str not in sys.path:
        sys.path.insert(0, scripts_str)
    from eval_lab import cli as eval_cli  # type: ignore import-not-found

    return eval_cli


def _call_run_evaluation_suite(**kwargs: Any) -> dict[str, Any]:
    """Gọi eval_lab.cli.run_evaluation_suite an toàn theo đúng chữ ký hàm hiện có."""
    eval_cli = _load_eval_cli()
    fn = eval_cli.run_evaluation_suite
    sig = inspect.signature(fn)
    accepts_var_kw = any(
        p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()
    )
    filtered_kwargs = (
        kwargs
        if accepts_var_kw
        else {k: v for k, v in kwargs.items() if k in sig.parameters}
    )
    result = fn(**filtered_kwargs)
    if not isinstance(result, dict):
        raise RuntimeError("run_evaluation_suite không trả về đối tượng dict hợp lệ.")
    return result


def _validate_safe_segment(raw_segment: str) -> str | None:
    """Xác thực một thành phần đường dẫn đơn để chặn hoàn toàn path traversal."""
    if not raw_segment:
        return None
    # Chặn cả dạng mã hóa phần trăm lẫn ký tự phân tách trước khi giải mã
    lowered = raw_segment.lower()
    if (
        "/" in raw_segment
        or "\\" in raw_segment
        or "\x00" in raw_segment
        or "%2f" in lowered
        or "%5c" in lowered
        or "%00" in lowered
    ):
        return None
    decoded = unquote(raw_segment)
    if (
        not decoded
        or "/" in decoded
        or "\\" in decoded
        or "\x00" in decoded
        or ".." in decoded
    ):
        return None
    if not _SAFE_SEGMENT_RE.match(decoded):
        return None
    return decoded


def _resolve_safe_child(base_dir: Path, raw_segment: str) -> Path | None:
    """Trả về đường dẫn con đã chuẩn hóa nếu nằm gọn bên trong base_dir, ngược lại None."""
    segment = _validate_safe_segment(raw_segment)
    if segment is None:
        return None
    base_resolved = base_dir.resolve()
    candidate = (base_resolved / segment).resolve()
    try:
        candidate.relative_to(base_resolved)
    except ValueError:
        return None
    if candidate == base_resolved:
        return None
    return candidate


def _allocate_run_dir(parent_dir: Path) -> Path:
    """Tạo tên thư mục phiên chạy mới không trùng lặp theo dấu thời gian UTC."""
    parent_dir.mkdir(parents=True, exist_ok=True)
    stamp = _dt.datetime.now(_dt.timezone.utc).strftime("run_%Y%m%d_%H%M%S")
    candidate = parent_dir / stamp
    suffix = 1
    while candidate.exists():
        candidate = parent_dir / f"{stamp}_{suffix:02d}"
        suffix += 1
    candidate.mkdir(parents=True, exist_ok=True)
    return candidate


def _sync_run_to_latest(source_dir: Path, latest_dir: Path) -> None:
    """Đồng bộ kết quả từ thư mục phiên mới sang thư mục latest để bảo toàn lịch sử."""
    src = source_dir.resolve()
    dst = latest_dir.resolve()
    if src == dst:
        return
    dst.mkdir(parents=True, exist_ok=True)
    for item in src.iterdir():
        target = dst / item.name
        if item.is_dir():
            if target.exists():
                shutil.rmtree(target)
            shutil.copytree(item, target)
        elif item.is_file():
            shutil.copy2(item, target)


def _list_sibling_runs(run_dir: Path) -> list[dict[str, Any]]:
    """Liệt kê tất cả thư mục phiên chạy anh em trong Path(run_dir).parent có summary.json."""
    parent_dir = run_dir.resolve().parent
    if not parent_dir.is_dir():
        return []
    latest_resolved = run_dir.resolve()
    runs: list[dict[str, Any]] = []
    for entry in parent_dir.iterdir():
        if not entry.is_dir():
            continue
        if _validate_safe_segment(entry.name) is None:
            continue
        summary_file = entry / "summary.json"
        if not summary_file.is_file():
            continue
        try:
            raw = json.loads(summary_file.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        if not isinstance(raw, dict):
            continue
        overall = raw.get("overall") if isinstance(raw.get("overall"), dict) else {}
        runs.append(
            {
                "id": entry.name,
                "run_id": raw.get("run_id") or entry.name,
                "created_at": raw.get("created_at") or "",
                "mean_score": overall.get("mean_score"),
                "std_score": overall.get("std_score"),
                "pass_at_1": overall.get("pass_at_1"),
                "pass_at_k": overall.get("pass_at_k"),
                "total_scenarios": overall.get("total_scenarios"),
                "total_trials": overall.get("total_trials"),
                "is_latest": entry.resolve() == latest_resolved,
            }
        )
    # Sắp xếp mới nhất lên đầu; nếu cùng mốc thời gian ưu tiên tên phiên lớn hơn
    runs.sort(
        key=lambda item: (
            str(item.get("created_at") or ""),
            1 if item.get("is_latest") else 0,
            str(item.get("id") or ""),
        ),
        reverse=True,
    )
    return runs


def render_standalone_dashboard(summary_dict: dict[str, Any]) -> str:
    """Kết xuất tệp dashboard.html tự chứa (CSS, JS và JSON nhúng nội tuyến).

    Mở trực tiếp bằng trình duyệt theo giao thức file:// vẫn hiển thị đầy đủ 4 tab,
    biểu đồ SVG tương tác và hộp thoại chi tiết mà không cần máy chủ chạy nền.
    """
    index_path = WEB_DIR / "index.html"
    css_path = WEB_DIR / "styles.css"
    js_path = WEB_DIR / "app.js"

    for asset in (index_path, css_path, js_path):
        if not asset.is_file():
            raise FileNotFoundError(f"Thiếu tài nguyên giao diện bắt buộc: {asset}")

    html_text = index_path.read_text(encoding="utf-8")
    css_text = _escape_closing_tag(css_path.read_text(encoding="utf-8"), "style")
    js_text = _escape_closing_tag(js_path.read_text(encoding="utf-8"), "script")
    safe_json = _escape_json_for_inline_script(_json_dumps_safe(summary_dict))

    inline_style = f"<style>\n{css_text}\n</style>"
    inline_scripts = (
        f"<script>window.__PRELOADED_SUMMARY__ = {safe_json};</script>\n"
        f"<script>\n{js_text}\n</script>"
    )

    if _STYLE_LINK_RE.search(html_text):
        html_text = _STYLE_LINK_RE.sub(lambda _: inline_style, html_text, count=1)
    else:
        html_text = html_text.replace("</head>", f"{inline_style}\n</head>", 1)

    if _APP_SCRIPT_RE.search(html_text):
        html_text = _APP_SCRIPT_RE.sub(lambda _: inline_scripts, html_text, count=1)
    else:
        html_text = html_text.replace("</body>", f"{inline_scripts}\n</body>", 1)

    return html_text


class EvalWorkbenchServer(ThreadingHTTPServer):
    """Máy chủ HTTP đa luồng lưu cấu hình run_dir và khóa đồng bộ chạy kiểm định."""

    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        request_handler_class: type[BaseHTTPRequestHandler],
        *,
        run_dir: Path,
        web_dir: Path = WEB_DIR,
        verbose: bool = False,
    ) -> None:
        self.run_dir = run_dir.resolve()
        self.web_dir = web_dir.resolve()
        self.run_lock = threading.Lock()
        self.verbose = verbose
        super().__init__(server_address, request_handler_class)


class EvalWorkbenchHandler(BaseHTTPRequestHandler):
    """Bộ xử lý REST API và tài nguyên tĩnh cho bàn làm việc kiểm định."""

    server: EvalWorkbenchServer  # Gợi ý kiểu tĩnh cho thuộc tính server

    def log_message(self, format: str, *args: Any) -> None:
        """Ẩn log truy cập ồn ào mặc định; chỉ in khi bật cờ verbose."""
        if getattr(self.server, "verbose", False):
            super().log_message(format, *args)

    def _send_bytes(
        self,
        status: int,
        content_type: str,
        payload: bytes,
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(payload)

    def _send_json(self, status: int, data: Any) -> None:
        body = _json_dumps_safe(data).encode("utf-8")
        self._send_bytes(status, "application/json; charset=utf-8", body)

    def _serve_web_file(self, filename: str, content_type: str) -> None:
        target = _resolve_safe_child(self.server.web_dir, filename)
        if target is None or not target.is_file():
            self._send_json(
                HTTPStatus.NOT_FOUND,
                {"ok": False, "error": f"Không tìm thấy tài nguyên tĩnh: {filename}"},
            )
            return
        try:
            data = target.read_bytes()
        except OSError as exc:
            self._send_json(
                HTTPStatus.INTERNAL_SERVER_ERROR,
                {"ok": False, "error": f"Không thể đọc tệp giao diện: {exc}"},
            )
            return
        self._send_bytes(HTTPStatus.OK, content_type, data)

    def _read_json_body(self) -> tuple[dict[str, Any] | None, str | None, int]:
        raw_len = self.headers.get("Content-Length")
        if raw_len is None or raw_len.strip() == "":
            return {}, None, HTTPStatus.OK
        try:
            length = int(raw_len)
        except ValueError:
            return None, "Header Content-Length không hợp lệ.", HTTPStatus.BAD_REQUEST
        if length < 0:
            return None, "Header Content-Length âm không hợp lệ.", HTTPStatus.BAD_REQUEST
        if length > _MAX_BODY_BYTES:
            return (
                None,
                "Dữ liệu gửi lên vượt quá giới hạn 1 MB.",
                HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
            )
        if length == 0:
            return {}, None, HTTPStatus.OK
        raw_bytes = self.rfile.read(length)
        try:
            parsed = json.loads(raw_bytes.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            return None, f"Payload JSON không hợp lệ: {exc}", HTTPStatus.BAD_REQUEST
        if not isinstance(parsed, dict):
            return None, "Payload JSON phải là một đối tượng (object).", HTTPStatus.BAD_REQUEST
        return parsed, None, HTTPStatus.OK

    def _handle_get_chart(self, raw_name: str) -> None:
        charts_dir = self.server.run_dir / "charts"
        target = _resolve_safe_child(charts_dir, raw_name)
        if target is None:
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"ok": False, "error": "Tên tệp biểu đồ không hợp lệ."},
            )
            return
        if not target.is_file():
            self._send_json(
                HTTPStatus.NOT_FOUND,
                {"ok": False, "error": "Không tìm thấy tệp biểu đồ yêu cầu."},
            )
            return
        ext = target.suffix.lower()
        content_type = _CHART_MIME_TYPES.get(
            ext,
            mimetypes.guess_type(target.name)[0] or "application/octet-stream",
        )
        try:
            self._send_bytes(HTTPStatus.OK, content_type, target.read_bytes())
        except OSError as exc:
            self._send_json(
                HTTPStatus.INTERNAL_SERVER_ERROR,
                {"ok": False, "error": f"Lỗi đọc tệp biểu đồ: {exc}"},
            )

    def _handle_get_latest(self) -> None:
        summary_path = self.server.run_dir / "summary.json"
        if not summary_path.is_file():
            # Khóa khi khởi tạo lười để tránh nhiều tab trình duyệt cùng kích hoạt chạy bộ kiểm định
            with self.server.run_lock:
                if not summary_path.is_file():
                    self.server.run_dir.mkdir(parents=True, exist_ok=True)
                    try:
                        summary = _call_run_evaluation_suite(
                            trials=3,
                            out_dir=str(self.server.run_dir),
                        )
                        self._send_json(HTTPStatus.OK, summary)
                        return
                    except ImportError as exc:
                        self._send_json(
                            HTTPStatus.SERVICE_UNAVAILABLE,
                            {
                                "ok": False,
                                "error": f"Chưa sẵn sàng lõi đánh giá eval_lab.cli: {exc}",
                            },
                        )
                        return
                    except Exception as exc:
                        self._send_json(
                            HTTPStatus.INTERNAL_SERVER_ERROR,
                            {
                                "ok": False,
                                "error": f"Lỗi khi tự khởi chạy kiểm định lần đầu: {exc}",
                            },
                        )
                        return
        try:
            data = json.loads(summary_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            self._send_json(
                HTTPStatus.INTERNAL_SERVER_ERROR,
                {"ok": False, "error": f"Không thể đọc summary.json: {exc}"},
            )
            return
        self._send_json(HTTPStatus.OK, data)

    def _handle_get_run_by_id(self, raw_run_id: str) -> None:
        parent_dir = self.server.run_dir.parent
        target_dir = _resolve_safe_child(parent_dir, raw_run_id)
        if target_dir is None:
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"ok": False, "error": "Mã phiên chạy không hợp lệ."},
            )
            return
        summary_path = target_dir / "summary.json"
        if not summary_path.is_file():
            self._send_json(
                HTTPStatus.NOT_FOUND,
                {"ok": False, "error": "Không tìm thấy summary.json của phiên chạy này."},
            )
            return
        try:
            data = json.loads(summary_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            self._send_json(
                HTTPStatus.INTERNAL_SERVER_ERROR,
                {"ok": False, "error": f"Lỗi đọc summary.json phiên lịch sử: {exc}"},
            )
            return
        self._send_json(HTTPStatus.OK, data)

    def _handle_post_run(self) -> None:
        payload, err, err_status = self._read_json_body()
        if err is not None or payload is None:
            self._send_json(err_status, {"ok": False, "error": err})
            return

        # Kiểm tra tham số trials: số nguyên từ 1 đến 10
        trials = payload.get("trials", 3)
        if isinstance(trials, bool) or not isinstance(trials, int) or not (1 <= trials <= 10):
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {
                    "ok": False,
                    "error": "Tham số trials phải là số nguyên từ 1 đến 10.",
                },
            )
            return

        # Kiểm tra tham số seed
        seed = payload.get("seed", 42)
        if isinstance(seed, bool) or not isinstance(seed, int):
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"ok": False, "error": "Tham số seed phải là số nguyên."},
            )
            return

        # Kiểm tra only_builtin
        only_builtin = payload.get("only_builtin", False)
        if not isinstance(only_builtin, bool):
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"ok": False, "error": "Tham số only_builtin phải là kiểu boolean."},
            )
            return

        # Kiểm tra scan_dirs
        raw_scan_dirs = payload.get("scan_dirs", None)
        scan_dirs: list[str] | None
        if raw_scan_dirs is None:
            scan_dirs = None
        elif isinstance(raw_scan_dirs, list) and all(
            isinstance(item, str) for item in raw_scan_dirs
        ):
            cleaned_dirs = [item.strip() for item in raw_scan_dirs if item.strip()]
            scan_dirs = cleaned_dirs if cleaned_dirs else None
        else:
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {
                    "ok": False,
                    "error": "Tham số scan_dirs phải là danh sách chuỗi đường dẫn.",
                },
            )
            return

        # Kiểm tra tùy chọn baseline_run_id (nếu người dùng muốn đối chiếu với một phiên cụ thể)
        baseline_run_id = payload.get("baseline_run_id")
        explicit_baseline: Path | None = None
        if baseline_run_id is not None and baseline_run_id != "":
            if not isinstance(baseline_run_id, str):
                self._send_json(
                    HTTPStatus.BAD_REQUEST,
                    {"ok": False, "error": "Tham số baseline_run_id phải là chuỗi."},
                )
                return
            candidate_dir = _resolve_safe_child(self.server.run_dir.parent, baseline_run_id)
            if candidate_dir is None or not (candidate_dir / "summary.json").is_file():
                self._send_json(
                    HTTPStatus.BAD_REQUEST,
                    {"ok": False, "error": "Phiên chuẩn đối chiếu không tồn tại hoặc không hợp lệ."},
                )
                return
            explicit_baseline = candidate_dir / "summary.json"

        with self.server.run_lock:
            parent_dir = self.server.run_dir.parent
            new_run_dir = _allocate_run_dir(parent_dir)

            # Nếu chưa chỉ định baseline rõ ràng, đối chiếu tự động với bản latest trước đó (nếu có)
            effective_baseline = explicit_baseline
            prev_latest_summary = self.server.run_dir / "summary.json"
            if effective_baseline is None and prev_latest_summary.is_file():
                effective_baseline = prev_latest_summary

            try:
                summary = _call_run_evaluation_suite(
                    scan_dirs=scan_dirs,
                    trials=trials,
                    only_builtin=only_builtin,
                    seed=seed,
                    out_dir=str(new_run_dir),
                    baseline_path=str(effective_baseline) if effective_baseline else None,
                )
                # Bảo đảm summary.json tồn tại trong thư mục phiên mới trước khi đồng bộ sang latest
                new_summary_path = new_run_dir / "summary.json"
                if not new_summary_path.is_file():
                    new_summary_path.write_text(
                        _json_dumps_safe(summary),
                        encoding="utf-8",
                    )
                _sync_run_to_latest(new_run_dir, self.server.run_dir)
            except ImportError as exc:
                self._send_json(
                    HTTPStatus.SERVICE_UNAVAILABLE,
                    {
                        "ok": False,
                        "error": f"Chưa sẵn sàng lõi đánh giá eval_lab.cli: {exc}",
                    },
                )
                return
            except Exception as exc:
                self._send_json(
                    HTTPStatus.INTERNAL_SERVER_ERROR,
                    {"ok": False, "error": f"Lỗi trong quá trình chạy kiểm định: {exc}"},
                )
                return

        self._send_json(HTTPStatus.OK, summary)

    def do_GET(self) -> None:  # noqa: N802 (chuẩn BaseHTTPRequestHandler)
        path = urlsplit(self.path).path

        if path in ("/", "/index.html"):
            self._serve_web_file("index.html", "text/html; charset=utf-8")
            return
        if path == "/styles.css":
            self._serve_web_file("styles.css", "text/css; charset=utf-8")
            return
        if path == "/app.js":
            self._serve_web_file("app.js", "application/javascript; charset=utf-8")
            return
        if path.startswith("/charts/"):
            self._handle_get_chart(path[len("/charts/") :])
            return
        if path == "/api/health":
            self._send_json(
                HTTPStatus.OK,
                {
                    "ok": True,
                    "service": "thesis-eval-workbench",
                    "run_dir": str(self.server.run_dir),
                },
            )
            return
        if path == "/api/latest":
            self._handle_get_latest()
            return
        if path == "/api/runs":
            self._send_json(
                HTTPStatus.OK,
                {"ok": True, "runs": _list_sibling_runs(self.server.run_dir)},
            )
            return
        if path.startswith("/api/runs/"):
            self._handle_get_run_by_id(path[len("/api/runs/") :])
            return

        self._send_json(
            HTTPStatus.NOT_FOUND,
            {"ok": False, "error": f"Không tìm thấy đường dẫn: {path}"},
        )

    def _handle_post_integrity(self) -> None:
        """Endpoint nhẹ chạy bộ kiểm định đạo văn 7 tầng & văn phong AI ngay từ Workbench."""
        payload, err, err_status = self._read_json_body()
        if err is not None or payload is None:
            self._send_json(err_status, {"ok": False, "error": err})
            return
        target_path = payload.get("target_path")
        target_text = payload.get("text")
        compare_paths = payload.get("compare_paths") or []
        whitelist_paths = payload.get("whitelist_paths") or []
        if not target_path and target_text is None:
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"ok": False, "error": "Cần truyền 'target_path' hoặc 'text' để kiểm định."},
            )
            return
        try:
            scripts_str = str(SCRIPTS_ROOT)
            if scripts_str not in sys.path:
                sys.path.insert(0, scripts_str)
            from integrity import run_integrity_audit  # type: ignore import-not-found

            result = run_integrity_audit(
                target_path=str(target_path) if target_path else None,
                target_text=str(target_text) if target_text is not None else None,
                compare_paths=[str(p) for p in compare_paths],
                whitelist_paths=[str(p) for p in whitelist_paths],
            )
            self._send_json(HTTPStatus.OK, {"ok": True, "report": result})
        except FileNotFoundError as exc:
            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(
                HTTPStatus.INTERNAL_SERVER_ERROR,
                {"ok": False, "error": f"Lỗi chạy kiểm định integrity: {exc}"},
            )

    def do_POST(self) -> None:  # noqa: N802 (chuẩn BaseHTTPRequestHandler)
        path = urlsplit(self.path).path
        if path == "/api/run":
            self._handle_post_run()
            return
        if path == "/api/integrity":
            self._handle_post_integrity()
            return
        self._send_json(
            HTTPStatus.NOT_FOUND,
            {"ok": False, "error": f"Endpoint POST không được hỗ trợ: {path}"},
        )


def create_server(
    host: str = "127.0.0.1",
    port: int = 8788,
    run_dir: str = "./output/eval_runs/latest",
    *,
    verbose: bool = False,
) -> ThreadingHTTPServer:
    """Khởi tạo đối tượng ThreadingHTTPServer cho bàn làm việc kiểm định."""
    return EvalWorkbenchServer(
        (host, port),
        EvalWorkbenchHandler,
        run_dir=Path(run_dir),
        web_dir=WEB_DIR,
        verbose=verbose,
    )


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Khởi chạy máy chủ giao diện trực quan cho bộ kiểm định và hồi quy Thesis."
    )
    parser.add_argument(
        "--host",
        default="127.0.0.1",
        help="Địa chỉ lắng nghe (mặc định: 127.0.0.1).",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=8788,
        help="Cổng HTTP (mặc định: 8788; truyền 0 để hệ điều hành tự chọn).",
    )
    parser.add_argument(
        "--run-dir",
        default="./output/eval_runs/latest",
        help="Thư mục chứa kết quả kiểm định mới nhất (mặc định: ./output/eval_runs/latest).",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Bật ghi log truy cập HTTP ra stderr.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_arg_parser()
    args = parser.parse_args(argv)
    server = create_server(
        host=args.host,
        port=args.port,
        run_dir=args.run_dir,
        verbose=args.verbose,
    )
    bound_host, bound_port = server.server_address[:2]
    print(f"Thesis Eval Workbench đang lắng nghe tại http://{bound_host}:{bound_port}")
    print(f"Thư mục kết quả: {Path(args.run_dir).resolve()}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nĐã dừng máy chủ.")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
