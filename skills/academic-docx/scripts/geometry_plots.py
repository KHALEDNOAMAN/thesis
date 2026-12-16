"""
Động cơ dựng hình Hình học Euclid/Giải tích 2D và Hình học Không gian 3D chuẩn ấn phẩm học thuật.

Đặc điểm thiết kế:
- Chạy hoàn toàn headless (`matplotlib.use("Agg")`), thiết lập `mathtext.fontset = "stix"`
  kết hợp font chữ `Times New Roman` (đủ 100% dấu tiếng Việt, fallback sang `STIXGeneral`
  nếu môi trường không có Times New Roman) để ký hiệu toán và chữ Việt khớp với báo cáo Word.
- `GeometryScene2D`: Dựng hình bằng đại số vector chính xác (sai số máy < 1e-12), hỗ trợ
  giao điểm đường-đường, đường-tròn, tròn-tròn, đường tròn ngoại/nội tiếp, trực tâm, trọng tâm,
  tiếp tuyến, bao lồi (`scipy.spatial.ConvexHull`), đồ thị hàm số & tô miền tích phân,
  cùng thuật toán tự đẩy nhãn đỉnh (Angular Label Repulsion) tránh đè nét vẽ.
- `GeometryScene3D`: Chiếu trực giao theo góc nhìn `(elev, azim)`, tự tính pháp tuyến mặt
  hướng ra ngoài dựa trên tâm khối đa diện và kiểm tra tia khuất để phân loại cạnh nhìn thấy
  (`solid`) và cạnh khuất / đường đi qua lõi khối (`dashed`), kèm ký hiệu góc vuông 3D dạng
  hình bình hành chiếu phối cảnh.
- `render_tikz_or_fallback`: Tự phát hiện `pdflatex`/`xelatex`/`tectonic`; nếu có sẽ biên dịch
  TikZ -> PDF -> PNG 300 DPI qua PyMuPDF (`fitz`), nếu không có sẽ gọi fallback Matplotlib STIX.
"""
from __future__ import annotations

import math
import os
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Sequence

import matplotlib

matplotlib.use("Agg")

import matplotlib.font_manager as fm  # noqa: E402
import matplotlib.patches as mpatches  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from scipy.spatial import ConvexHull  # noqa: E402


def _configure_academic_rcparams() -> None:
    """Cấu hình font STIX cho công thức LaTeX và Times New Roman cho chữ Việt chuẩn ấn phẩm."""
    available = {f.name for f in fm.fontManager.ttflist}
    # STIXGeneral trên một số máy thiếu 44 dấu tiếng Việt tổ hợp nên ưu tiên Times New Roman
    # cho văn bản thường và dùng mathtext.fontset="stix" cho toàn bộ ký hiệu toán $...$.
    preferred_family = "Times New Roman" if "Times New Roman" in available else "STIXGeneral"
    matplotlib.rcParams["mathtext.fontset"] = "stix"
    matplotlib.rcParams["font.family"] = preferred_family
    matplotlib.rcParams["font.serif"] = ["Times New Roman", "STIXGeneral", "DejaVu Serif"]
    matplotlib.rcParams["axes.unicode_minus"] = True


_configure_academic_rcparams()

_LINESTYLE_MAP: dict[str, Any] = {
    "solid": "-",
    "-": "-",
    "dashed": (0, (5.0, 3.2)),
    "--": (0, (5.0, 3.2)),
    "dotted": (0, (1.4, 2.2)),
    ":": (0, (1.4, 2.2)),
    "dashdot": "-.",
    "-.": "-.",
}

_EPS = 1e-12


def _resolve_linestyle(style: str) -> Any:
    return _LINESTYLE_MAP.get(style, style)


def _format_default_math_label(name: str) -> str:
    """Định dạng nhãn mặc định kiểu LaTeX (`A` -> `$A$`, `A'` -> `$A'$`, giữ nguyên nếu đã có `$`)."""
    if not name:
        return ""
    if "$" in name:
        return name
    return f"${name}$"


def compute_repelled_label_angle(
    incident_angles: Sequence[float],
    outward_angle: float | None = None,
) -> float:
    """Thuật toán Angular Label Repulsion: tìm hướng phân giác của cung trống lớn nhất quanh đỉnh.

    Lý do: Thay vì đặt nhãn cố định ở một góc (dễ đè lên cạnh hoặc đường cao đi qua đỉnh),
    ta sắp xếp mọi góc tia nối tới đỉnh theo chiều kim đồng hồ/ngược chiều trong [0, 2π),
    tính toàn bộ khe hở góc liên tiếp và đặt nhãn đúng giữa khe rộng nhất. Nếu hai khe xấp xỉ
    bằng nhau (ví dụ điểm nằm giữa một đoạn thẳng có hai khe 180°), ưu tiên hướng quay ra ngoài
    so với tâm hình vẽ (`outward_angle`).
    """
    if not incident_angles:
        return outward_angle if outward_angle is not None else math.pi / 4.0

    # Chuẩn hóa góc vào [0, 2π) và lọc trùng góc rất sát nhau
    norm_angles = sorted((a % (2.0 * math.pi)) for a in incident_angles)
    dedup: list[float] = []
    for ang in norm_angles:
        if not dedup or abs(ang - dedup[-1]) > 1e-4:
            dedup.append(ang)
    if len(dedup) > 1 and (2.0 * math.pi - dedup[-1] + dedup[0]) < 1e-4:
        dedup.pop()

    if len(dedup) == 1:
        return (dedup[0] + math.pi) % (2.0 * math.pi)

    candidates: list[tuple[float, float]] = []
    n = len(dedup)
    for idx in range(n):
        a0 = dedup[idx]
        a1 = dedup[(idx + 1) % n]
        gap = (a1 - a0) if idx < n - 1 else (a1 + 2.0 * math.pi - a0)
        mid = (a0 + 0.5 * gap) % (2.0 * math.pi)
        candidates.append((gap, mid))

    max_gap = max(g for g, _ in candidates)
    # Các khe có độ rộng xấp xỉ khe lớn nhất (sai khác < 6 độ) được phân định theo hướng ra ngoài
    best_group = [(g, m) for g, m in candidates if max_gap - g < math.radians(6.0)]
    if len(best_group) == 1 or outward_angle is None:
        return max(best_group, key=lambda x: x[0])[1]

    def _angular_dist(a: float, b: float) -> float:
        d = abs((a - b) % (2.0 * math.pi))
        return min(d, 2.0 * math.pi - d)

    return min(best_group, key=lambda x: _angular_dist(x[1], outward_angle))[1]


def _alignment_for_angle(angle_rad: float) -> tuple[str, str]:
    """Chọn cặp `(ha, va)` tương ứng với góc đẩy nhãn để chữ không chạm vào chấm đỉnh."""
    cx = math.cos(angle_rad)
    cy = math.sin(angle_rad)
    if cx > 0.35:
        ha = "left"
    elif cx < -0.35:
        ha = "right"
    else:
        ha = "center"

    if cy > 0.35:
        va = "bottom"
    elif cy < -0.35:
        va = "top"
    else:
        va = "center"
    return ha, va


def _cross2d(u: np.ndarray, v: np.ndarray) -> float:
    return float(u[0] * v[1] - u[1] * v[0])


# ---------------------------------------------------------------------------
# 1. Động cơ Hình học 2D (GeometryScene2D)
# ---------------------------------------------------------------------------


@dataclass
class _PointRecord2D:
    name: str
    xy: np.ndarray
    label: str
    label_offset: tuple[float, float] | None
    show_dot: bool
    color: str = "#111111"


class GeometryScene2D:
    """Dựng hình học Euclid & giải tích 2D chính xác bằng đại số vector và xuất ảnh PNG 300 DPI."""

    def __init__(self) -> None:
        self._points: dict[str, _PointRecord2D] = {}
        self._incident_rays: dict[str, list[float]] = {}
        self._segments: list[dict[str, Any]] = []
        self._lines: list[dict[str, Any]] = []
        self._rays: list[dict[str, Any]] = []
        self._vectors: list[dict[str, Any]] = []
        self._polygons: list[dict[str, Any]] = []
        self._circles: list[dict[str, Any]] = []
        self._arcs: list[dict[str, Any]] = []
        self._right_angles: list[dict[str, Any]] = []
        self._angle_marks: list[dict[str, Any]] = []
        self._curves: list[dict[str, Any]] = []
        self._shadings: list[dict[str, Any]] = []
        self._axes_cfg: dict[str, Any] | None = None

    # ---- Quản lý & giải mã điểm ----

    def _pt(self, p: str | Sequence[float] | np.ndarray) -> np.ndarray:
        """Chuyển tên điểm đã đăng ký hoặc tọa độ `(x, y)` thành vector numpy 2 chiều."""
        if isinstance(p, str):
            if p not in self._points:
                raise KeyError(f"Không tìm thấy điểm '{p}' trong GeometryScene2D")
            return self._points[p].xy.copy()
        arr = np.asarray(p, dtype=float)
        if arr.shape != (2,):
            raise ValueError(f"Tọa độ 2D phải có đúng 2 phần tử, nhận được shape={arr.shape}")
        return arr

    def _match_point_name(self, xy: np.ndarray, tol: float = 1e-7) -> str | None:
        """Tìm tên điểm đã đăng ký trùng tọa độ `xy` để tự động ghi nhận tia cho đẩy nhãn."""
        for name, rec in self._points.items():
            if float(np.linalg.norm(rec.xy - xy)) <= tol:
                return name
        return None

    def _record_ray_at(self, pt_ref: str | Sequence[float] | np.ndarray, target_xy: np.ndarray) -> None:
        origin_xy = self._pt(pt_ref)
        name = pt_ref if isinstance(pt_ref, str) else self._match_point_name(origin_xy)
        if name is None:
            return
        vec = target_xy - origin_xy
        if float(np.linalg.norm(vec)) > _EPS:
            self._incident_rays.setdefault(name, []).append(math.atan2(float(vec[1]), float(vec[0])))

    def _record_angle_at(self, pt_ref: str | Sequence[float] | np.ndarray, angle_rad: float) -> None:
        origin_xy = self._pt(pt_ref)
        name = pt_ref if isinstance(pt_ref, str) else self._match_point_name(origin_xy)
        if name is not None:
            self._incident_rays.setdefault(name, []).append(angle_rad)

    def add_point(
        self,
        name: str,
        x: float,
        y: float,
        label: str | None = None,
        label_offset: tuple[float, float] | None = None,
        show_dot: bool = True,
        color: str = "#111111",
    ) -> tuple[float, float]:
        """Đăng ký một điểm có tên trên mặt phẳng và trả về tọa độ `(x, y)`."""
        xy = np.array([float(x), float(y)], dtype=float)
        lbl = _format_default_math_label(name) if label is None else label
        self._points[name] = _PointRecord2D(
            name=name,
            xy=xy,
            label=lbl,
            label_offset=label_offset,
            show_dot=show_dot,
            color=color,
        )
        self._incident_rays.setdefault(name, [])
        return (float(xy[0]), float(xy[1]))

    def _maybe_register(
        self,
        xy: np.ndarray,
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        if name is not None:
            return self.add_point(name, float(xy[0]), float(xy[1]), label=label, show_dot=show_dot)
        return (float(xy[0]), float(xy[1]))

    # ---- Các phép dựng hình bằng đại số vector chính xác ----

    def midpoint(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        """Tính trung điểm đoạn `AB`."""
        m = 0.5 * (self._pt(A) + self._pt(B))
        return self._maybe_register(m, name=name, label=label, show_dot=show_dot)

    def perpendicular_foot(
        self,
        P: str | Sequence[float],
        A: str | Sequence[float],
        B: str | Sequence[float],
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        """Tính chân đường vuông góc hạ từ `P` xuống đường thẳng `AB`."""
        pP, pA, pB = self._pt(P), self._pt(A), self._pt(B)
        u = pB - pA
        denom = float(np.dot(u, u))
        if denom < _EPS:
            raise ValueError("Hai điểm A và B trùng nhau, không xác định được đường thẳng AB")
        t = float(np.dot(pP - pA, u)) / denom
        foot = pA + t * u
        return self._maybe_register(foot, name=name, label=label, show_dot=show_dot)

    def intersection_line_line(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        C: str | Sequence[float],
        D: str | Sequence[float],
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        """Tính giao điểm duy nhất của hai đường thẳng `AB` và `CD`."""
        pA, pB, pC, pD = self._pt(A), self._pt(B), self._pt(C), self._pt(D)
        d1 = pB - pA
        d2 = pD - pC
        denom = _cross2d(d1, d2)
        if abs(denom) < _EPS:
            raise ValueError("Hai đường thẳng song song hoặc trùng nhau, không có giao điểm duy nhất")
        t = _cross2d(pC - pA, d2) / denom
        inter = pA + t * d1
        return self._maybe_register(inter, name=name, label=label, show_dot=show_dot)

    def intersection_line_circle(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        center: str | Sequence[float],
        r: float,
    ) -> list[tuple[float, float]]:
        """Tính các giao điểm (0, 1 hoặc 2 điểm) giữa đường thẳng `AB` và đường tròn `(center, r)`."""
        if r < 0:
            raise ValueError("Bán kính đường tròn phải không âm")
        pA, pB, pO = self._pt(A), self._pt(B), self._pt(center)
        d = pB - pA
        norm_d = float(np.linalg.norm(d))
        if norm_d < _EPS:
            raise ValueError("Hai điểm A và B trùng nhau")
        u = d / norm_d
        t_foot = float(np.dot(pO - pA, u))
        foot = pA + t_foot * u
        dist = float(np.linalg.norm(foot - pO))
        if dist > r + 1e-10:
            return []
        if abs(dist - r) <= 1e-10:
            return [(float(foot[0]), float(foot[1]))]
        h = math.sqrt(max(0.0, r * r - dist * dist))
        p1 = foot - h * u
        p2 = foot + h * u
        return [(float(p1[0]), float(p1[1])), (float(p2[0]), float(p2[1]))]

    def intersection_circle_circle(
        self,
        c1: str | Sequence[float],
        r1: float,
        c2: str | Sequence[float],
        r2: float,
    ) -> list[tuple[float, float]]:
        """Tính các giao điểm (0, 1 hoặc 2 điểm) giữa hai đường tròn `(c1, r1)` và `(c2, r2)`."""
        if r1 < 0 or r2 < 0:
            raise ValueError("Bán kính đường tròn phải không âm")
        p1, p2 = self._pt(c1), self._pt(c2)
        diff = p2 - p1
        d = float(np.linalg.norm(diff))
        if d < _EPS or d > r1 + r2 + 1e-10 or d < abs(r1 - r2) - 1e-10:
            return []
        a = (r1 * r1 - r2 * r2 + d * d) / (2.0 * d)
        h_sq = r1 * r1 - a * a
        u = diff / d
        base = p1 + a * u
        if h_sq <= 1e-10:
            return [(float(base[0]), float(base[1]))]
        h = math.sqrt(max(0.0, h_sq))
        perp = np.array([-u[1], u[0]], dtype=float)
        x1 = base + h * perp
        x2 = base - h * perp
        return [(float(x1[0]), float(x1[1])), (float(x2[0]), float(x2[1]))]

    def circumcircle(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        C: str | Sequence[float],
    ) -> tuple[tuple[float, float], float]:
        """Tính tâm `O` và bán kính `R` của đường tròn ngoại tiếp tam giác `ABC`."""
        pA, pB, pC = self._pt(A), self._pt(B), self._pt(C)
        ax, ay = float(pA[0]), float(pA[1])
        bx, by = float(pB[0]), float(pB[1])
        cx, cy = float(pC[0]), float(pC[1])
        d = 2.0 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by))
        if abs(d) < _EPS:
            raise ValueError("Ba điểm A, B, C thẳng hàng, không tồn tại đường tròn ngoại tiếp")
        a2 = ax * ax + ay * ay
        b2 = bx * bx + by * by
        c2 = cx * cx + cy * cy
        ox = (a2 * (by - cy) + b2 * (cy - ay) + c2 * (ay - by)) / d
        oy = (a2 * (cx - bx) + b2 * (ax - cx) + c2 * (bx - ax)) / d
        center = np.array([ox, oy], dtype=float)
        radius = float(np.linalg.norm(center - pA))
        return ((ox, oy), radius)

    def incircle(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        C: str | Sequence[float],
    ) -> tuple[tuple[float, float], float]:
        """Tính tâm `I` và bán kính `r` của đường tròn nội tiếp tam giác `ABC`."""
        pA, pB, pC = self._pt(A), self._pt(B), self._pt(C)
        a = float(np.linalg.norm(pB - pC))
        b = float(np.linalg.norm(pC - pA))
        c = float(np.linalg.norm(pA - pB))
        area = 0.5 * abs(_cross2d(pB - pA, pC - pA))
        if area < _EPS:
            raise ValueError("Ba điểm A, B, C thẳng hàng, không tồn tại đường tròn nội tiếp")
        perim = a + b + c
        center = (a * pA + b * pB + c * pC) / perim
        radius = 2.0 * area / perim
        return ((float(center[0]), float(center[1])), float(radius))

    def centroid(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        C: str | Sequence[float],
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        """Tính trọng tâm `G` của tam giác `ABC`."""
        g = (self._pt(A) + self._pt(B) + self._pt(C)) / 3.0
        return self._maybe_register(g, name=name, label=label, show_dot=show_dot)

    def orthocenter(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        C: str | Sequence[float],
        name: str | None = None,
        label: str | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float]:
        """Tính trực tâm `H` của tam giác `ABC` bằng đồng nhất thức Euler `H = A + B + C - 2O`."""
        pA, pB, pC = self._pt(A), self._pt(B), self._pt(C)
        o_xy, _ = self.circumcircle(pA, pB, pC)
        h = pA + pB + pC - 2.0 * np.asarray(o_xy, dtype=float)
        return self._maybe_register(h, name=name, label=label, show_dot=show_dot)

    def tangent_points(
        self,
        P: str | Sequence[float],
        center: str | Sequence[float],
        r: float,
    ) -> list[tuple[float, float]]:
        """Tính các tiếp điểm kẻ từ điểm ngoài `P` tới đường tròn `(center, r)`."""
        if r <= 0:
            raise ValueError("Bán kính đường tròn phải dương")
        pP, pO = self._pt(P), self._pt(center)
        v = pP - pO
        d = float(np.linalg.norm(v))
        if d < r - 1e-10:
            return []
        if abs(d - r) <= 1e-10:
            return [(float(pP[0]), float(pP[1]))]
        u = v / d
        w = np.array([-u[1], u[0]], dtype=float)
        cos_a = r / d
        sin_a = math.sqrt(max(0.0, 1.0 - cos_a * cos_a))
        t1 = pO + r * (cos_a * u + sin_a * w)
        t2 = pO + r * (cos_a * u - sin_a * w)
        return [(float(t1[0]), float(t1[1])), (float(t2[0]), float(t2[1]))]

    def convex_hull_polygon(
        self,
        points: Sequence[str | Sequence[float]],
    ) -> list[tuple[float, float]]:
        """Tìm đa giác bao lồi (theo chiều ngược kim đồng hồ) bằng `scipy.spatial.ConvexHull`."""
        pts = np.array([self._pt(p) for p in points], dtype=float)
        if len(pts) < 3:
            raise ValueError("Cần ít nhất 3 điểm không thẳng hàng để tính bao lồi")
        hull = ConvexHull(pts)
        return [(float(pts[idx, 0]), float(pts[idx, 1])) for idx in hull.vertices]

    # ---- Đối tượng vẽ ----

    def add_segment(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        style: str = "solid",
        lw: float = 1.3,
        color: str = "#111111",
        ticks: int = 0,
        label: str | None = None,
        label_offset: tuple[float, float] | None = None,
    ) -> GeometryScene2D:
        """Thêm đoạn thẳng nối `A` và `B`, tùy chọn vạch ký hiệu bằng nhau (`ticks`) và nhãn."""
        pA, pB = self._pt(A), self._pt(B)
        self._segments.append(
            {
                "A": pA,
                "B": pB,
                "style": style,
                "lw": lw,
                "color": color,
                "ticks": int(ticks),
                "label": label,
                "label_offset": label_offset,
            }
        )
        self._record_ray_at(A, pB)
        self._record_ray_at(B, pA)
        return self

    def add_line(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        style: str = "solid",
        lw: float = 1.1,
        color: str = "#333333",
        extend: float = 0.35,
        label: str | None = None,
    ) -> GeometryScene2D:
        """Thêm đường thẳng đi qua `A` và `B`, kéo dài đều về hai phía."""
        pA, pB = self._pt(A), self._pt(B)
        d = pB - pA
        if float(np.linalg.norm(d)) < _EPS:
            raise ValueError("Hai điểm A và B trùng nhau")
        self._lines.append({"A": pA, "B": pB, "style": style, "lw": lw, "color": color, "extend": extend, "label": label})
        ang_ab = math.atan2(float(d[1]), float(d[0]))
        ang_ba = (ang_ab + math.pi) % (2.0 * math.pi)
        self._record_angle_at(A, ang_ab)
        self._record_angle_at(A, ang_ba)
        self._record_angle_at(B, ang_ab)
        self._record_angle_at(B, ang_ba)
        return self

    def add_ray(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        style: str = "solid",
        lw: float = 1.2,
        color: str = "#111111",
        extend: float = 0.4,
        arrow: bool = False,
        label: str | None = None,
    ) -> GeometryScene2D:
        """Thêm tia gốc `A` đi qua `B` và kéo dài quá `B`."""
        pA, pB = self._pt(A), self._pt(B)
        d = pB - pA
        if float(np.linalg.norm(d)) < _EPS:
            raise ValueError("Hai điểm A và B trùng nhau")
        self._rays.append(
            {"A": pA, "B": pB, "style": style, "lw": lw, "color": color, "extend": extend, "arrow": arrow, "label": label}
        )
        ang_ab = math.atan2(float(d[1]), float(d[0]))
        ang_ba = (ang_ab + math.pi) % (2.0 * math.pi)
        self._record_angle_at(A, ang_ab)
        self._record_angle_at(B, ang_ab)
        self._record_angle_at(B, ang_ba)
        return self

    def add_vector(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        label: str | None = None,
        color: str = "#1F4E79",
        lw: float = 1.5,
    ) -> GeometryScene2D:
        """Thêm mũi tên vector từ `A` tới `B`."""
        pA, pB = self._pt(A), self._pt(B)
        self._vectors.append({"A": pA, "B": pB, "label": label, "color": color, "lw": lw})
        self._record_ray_at(A, pB)
        self._record_ray_at(B, pA)
        return self

    def add_polygon(
        self,
        points: Sequence[str | Sequence[float]],
        facecolor: str | None = None,
        alpha: float = 0.12,
        hatch: str | None = None,
        edgecolor: str | None = None,
        lw: float = 1.2,
        style: str = "solid",
    ) -> GeometryScene2D:
        """Thêm đa giác tô mờ (hoặc gạch chéo `hatch`) và tùy chọn viền."""
        pts = [self._pt(p) for p in points]
        if len(pts) < 3:
            raise ValueError("Đa giác cần ít nhất 3 đỉnh")
        self._polygons.append(
            {
                "pts": np.array(pts, dtype=float),
                "facecolor": "#1F4E79" if (facecolor is None and alpha > 0) else (facecolor or "none"),
                "alpha": alpha,
                "hatch": hatch,
                "edgecolor": edgecolor,
                "lw": lw,
                "style": style,
            }
        )
        n = len(points)
        for i in range(n):
            self._record_ray_at(points[i], pts[(i + 1) % n])
            self._record_ray_at(points[i], pts[(i - 1) % n])
        return self

    def add_circle(
        self,
        center: str | Sequence[float],
        r: float,
        style: str = "solid",
        lw: float = 1.2,
        color: str = "#1F4E79",
        facecolor: str = "none",
        alpha: float = 1.0,
        label: str | None = None,
    ) -> GeometryScene2D:
        """Thêm đường tròn `(center, r)`."""
        pO = self._pt(center)
        self._circles.append(
            {
                "center": pO,
                "r": float(r),
                "style": style,
                "lw": lw,
                "color": color,
                "facecolor": facecolor,
                "alpha": alpha,
                "label": label,
            }
        )
        return self

    def add_arc(
        self,
        center: str | Sequence[float],
        r: float,
        theta1_deg: float,
        theta2_deg: float,
        style: str = "solid",
        lw: float = 1.2,
        color: str = "#111111",
        label: str | None = None,
    ) -> GeometryScene2D:
        """Thêm cung tròn tâm `center`, bán kính `r`, từ góc `theta1_deg` đến `theta2_deg` (độ)."""
        pO = self._pt(center)
        self._arcs.append(
            {
                "center": pO,
                "r": float(r),
                "theta1": float(theta1_deg),
                "theta2": float(theta2_deg),
                "style": style,
                "lw": lw,
                "color": color,
                "label": label,
            }
        )
        return self

    def mark_right_angle(
        self,
        A: str | Sequence[float],
        V: str | Sequence[float],
        B: str | Sequence[float],
        size: float = 0.28,
        color: str = "#111111",
        lw: float = 1.0,
    ) -> GeometryScene2D:
        """Vẽ ký hiệu ô vuông góc vuông chuẩn tại đỉnh `V` giữa hai tia `VA` và `VB`."""
        pA, pV, pB = self._pt(A), self._pt(V), self._pt(B)
        u = pA - pV
        v = pB - pV
        nu, nv = float(np.linalg.norm(u)), float(np.linalg.norm(v))
        if nu < _EPS or nv < _EPS:
            raise ValueError("Tia tạo góc vuông bị suy biến")
        u /= nu
        v /= nv
        self._right_angles.append({"V": pV, "u": u, "v": v, "size": float(size), "color": color, "lw": lw})
        bis = u + v
        if float(np.linalg.norm(bis)) > _EPS:
            self._record_angle_at(V, math.atan2(float(bis[1]), float(bis[0])))
        return self

    def mark_angle(
        self,
        A: str | Sequence[float],
        V: str | Sequence[float],
        B: str | Sequence[float],
        label: str | None = None,
        radius: float = 0.45,
        arcs: int = 1,
        color: str = "#1F4E79",
        lw: float = 1.0,
    ) -> GeometryScene2D:
        """Vẽ cung đánh dấu góc trong giữa hai tia `VA` và `VB` tại đỉnh `V`, kèm nhãn góc."""
        pA, pV, pB = self._pt(A), self._pt(V), self._pt(B)
        u = pA - pV
        v = pB - pV
        if float(np.linalg.norm(u)) < _EPS or float(np.linalg.norm(v)) < _EPS:
            raise ValueError("Tia tạo góc bị suy biến")
        a1 = math.degrees(math.atan2(float(u[1]), float(u[0]))) % 360.0
        a2 = math.degrees(math.atan2(float(v[1]), float(v[0]))) % 360.0
        diff = (a2 - a1) % 360.0
        if diff <= 180.0:
            t1, span = a1, diff
        else:
            t1, span = a2, 360.0 - diff
        mid_rad = math.radians(t1 + 0.5 * span)
        self._angle_marks.append(
            {
                "V": pV,
                "theta1": t1,
                "theta2": t1 + span,
                "mid_rad": mid_rad,
                "radius": float(radius),
                "arcs": max(1, int(arcs)),
                "label": label,
                "color": color,
                "lw": lw,
            }
        )
        self._record_angle_at(V, mid_rad)
        return self

    def enable_axes(
        self,
        xlabel: str = "$x$",
        ylabel: str = "$y$",
        grid: bool = True,
        xlim: tuple[float, float] | None = None,
        ylim: tuple[float, float] | None = None,
        equal_aspect: bool | None = None,
    ) -> GeometryScene2D:
        """Bật hệ trục tọa độ Descartes `Oxy` cho hình học giải tích và đồ thị hàm số."""
        self._axes_cfg = {
            "xlabel": xlabel,
            "ylabel": ylabel,
            "grid": grid,
            "xlim": xlim,
            "ylim": ylim,
            "equal_aspect": equal_aspect,
        }
        return self

    def add_function_curve(
        self,
        fn: Callable[[Any], Any],
        xlim: tuple[float, float],
        label: str | None = None,
        style: str = "solid",
        color: str = "#1F4E79",
        lw: float = 1.6,
        samples: int = 400,
    ) -> GeometryScene2D:
        """Thêm đường cong đồ thị hàm số `y = fn(x)` trên đoạn `xlim = (x_min, x_max)`."""
        xs = np.linspace(float(xlim[0]), float(xlim[1]), max(20, int(samples)))
        try:
            ys = np.asarray(fn(xs), dtype=float)
            if ys.shape != xs.shape:
                raise ValueError("Non-vectorized return shape")
        except Exception:
            ys = np.array([float(fn(float(val))) for val in xs], dtype=float)
        ys = np.where(np.isfinite(ys), ys, np.nan)
        self._curves.append({"x": xs, "y": ys, "label": label, "style": style, "color": color, "lw": lw})
        return self

    def shade_between(
        self,
        x: Sequence[float] | np.ndarray,
        y1: Sequence[float] | np.ndarray | float,
        y2: Sequence[float] | np.ndarray | float,
        label: str | None = None,
        color: str = "#1F4E79",
        alpha: float = 0.18,
    ) -> GeometryScene2D:
        """Tô miền giới hạn giữa hai đường `y1(x)` và `y2(x)` (minh họa tích phân / miền nghiệm)."""
        self._shadings.append(
            {
                "x": np.asarray(x, dtype=float),
                "y1": np.asarray(y1, dtype=float) if np.ndim(y1) > 0 else float(y1),
                "y2": np.asarray(y2, dtype=float) if np.ndim(y2) > 0 else float(y2),
                "label": label,
                "color": color,
                "alpha": alpha,
            }
        )
        return self

    # ---- Kết xuất PNG 300 DPI ----

    def _collect_bounds(self) -> tuple[float, float, float, float]:
        xs: list[float] = []
        ys: list[float] = []

        def _add_pt(arr: np.ndarray) -> None:
            xs.append(float(arr[0]))
            ys.append(float(arr[1]))

        for rec in self._points.values():
            _add_pt(rec.xy)
        for seg in self._segments:
            _add_pt(seg["A"])
            _add_pt(seg["B"])
        for vec in self._vectors:
            _add_pt(vec["A"])
            _add_pt(vec["B"])
        for ln in self._lines:
            d = ln["B"] - ln["A"]
            _add_pt(ln["A"] - ln["extend"] * d)
            _add_pt(ln["B"] + ln["extend"] * d)
        for ry in self._rays:
            d = ry["B"] - ry["A"]
            _add_pt(ry["A"])
            _add_pt(ry["B"] + ry["extend"] * d)
        for poly in self._polygons:
            for pt in poly["pts"]:
                _add_pt(pt)
        for cir in self._circles:
            cx, cy = float(cir["center"][0]), float(cir["center"][1])
            r = cir["r"]
            xs.extend([cx - r, cx + r])
            ys.extend([cy - r, cy + r])
        for arc in self._arcs:
            cx, cy = float(arc["center"][0]), float(arc["center"][1])
            r = arc["r"]
            thetas = np.linspace(math.radians(arc["theta1"]), math.radians(arc["theta2"]), 24)
            xs.extend((cx + r * np.cos(thetas)).tolist())
            ys.extend((cy + r * np.sin(thetas)).tolist())
        for cv in self._curves:
            valid = np.isfinite(cv["y"])
            if np.any(valid):
                xs.extend(cv["x"][valid].tolist())
                ys.extend(cv["y"][valid].tolist())

        if not xs:
            return (-1.0, 1.0, -1.0, 1.0)
        return (min(xs), max(xs), min(ys), max(ys))

    def render(
        self,
        out_png: str,
        dpi: int = 300,
        figsize: tuple[float, float] = (5.6, 4.4),
        title: str | None = None,
    ) -> str:
        """Kết xuất hình học 2D ra tệp PNG 300 DPI với nhãn LaTeX đẩy tự động không đè nét."""
        out_path = Path(out_png)
        if out_path.parent:
            out_path.parent.mkdir(parents=True, exist_ok=True)

        fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
        fig.patch.set_facecolor("white")
        ax.set_facecolor("white")

        xmin, xmax, ymin, ymax = self._collect_bounds()
        span_x = max(xmax - xmin, 1.0)
        span_y = max(ymax - ymin, 1.0)
        span = max(span_x, span_y)
        scene_centroid = np.array([0.5 * (xmin + xmax), 0.5 * (ymin + ymax)], dtype=float)

        # 1. Tô miền tích phân & đa giác nền
        for sh in self._shadings:
            ax.fill_between(
                sh["x"],
                sh["y1"],
                sh["y2"],
                color=sh["color"],
                alpha=sh["alpha"],
                label=sh["label"],
                zorder=1,
            )

        for poly in self._polygons:
            patch = mpatches.Polygon(
                poly["pts"],
                closed=True,
                facecolor=poly["facecolor"],
                edgecolor=poly["edgecolor"] if poly["edgecolor"] else "none",
                linewidth=poly["lw"] if poly["edgecolor"] else 0.0,
                linestyle=_resolve_linestyle(poly["style"]),
                alpha=poly["alpha"] if poly["facecolor"] != "none" else 1.0,
                hatch=poly["hatch"],
                zorder=1.5,
            )
            ax.add_patch(patch)

        # 2. Đường tròn & cung tròn
        for cir in self._circles:
            patch = mpatches.Circle(
                (float(cir["center"][0]), float(cir["center"][1])),
                radius=cir["r"],
                facecolor=cir["facecolor"],
                edgecolor=cir["color"],
                linewidth=cir["lw"],
                linestyle=_resolve_linestyle(cir["style"]),
                alpha=cir["alpha"],
                zorder=2,
            )
            ax.add_patch(patch)
            if cir["label"]:
                ax.annotate(
                    cir["label"],
                    xy=(float(cir["center"][0]) + cir["r"] * 0.72, float(cir["center"][1]) + cir["r"] * 0.72),
                    xytext=(6, 6),
                    textcoords="offset points",
                    fontsize=10.5,
                    color=cir["color"],
                    zorder=6,
                )

        for arc in self._arcs:
            patch = mpatches.Arc(
                (float(arc["center"][0]), float(arc["center"][1])),
                width=2.0 * arc["r"],
                height=2.0 * arc["r"],
                angle=0.0,
                theta1=arc["theta1"],
                theta2=arc["theta2"],
                edgecolor=arc["color"],
                linewidth=arc["lw"],
                linestyle=_resolve_linestyle(arc["style"]),
                zorder=2.5,
            )
            ax.add_patch(patch)
            if arc["label"]:
                mid = math.radians(0.5 * (arc["theta1"] + arc["theta2"]))
                lx = float(arc["center"][0]) + (arc["r"] + 0.04 * span) * math.cos(mid)
                ly = float(arc["center"][1]) + (arc["r"] + 0.04 * span) * math.sin(mid)
                ax.text(lx, ly, arc["label"], fontsize=10.5, ha="center", va="center", color=arc["color"], zorder=6)

        # 3. Đường cong hàm số
        has_legend = any(cv["label"] for cv in self._curves) or any(sh["label"] for sh in self._shadings)
        for cv in self._curves:
            ax.plot(
                cv["x"],
                cv["y"],
                linestyle=_resolve_linestyle(cv["style"]),
                color=cv["color"],
                linewidth=cv["lw"],
                label=cv["label"],
                zorder=3,
            )

        # 4. Đường thẳng, tia, đoạn thẳng, vector
        for ln in self._lines:
            d = ln["B"] - ln["A"]
            p0 = ln["A"] - ln["extend"] * d
            p1 = ln["B"] + ln["extend"] * d
            ax.plot(
                [p0[0], p1[0]],
                [p0[1], p1[1]],
                linestyle=_resolve_linestyle(ln["style"]),
                color=ln["color"],
                linewidth=ln["lw"],
                zorder=2.8,
            )
            if ln["label"]:
                ax.annotate(
                    ln["label"],
                    xy=(float(p1[0]), float(p1[1])),
                    xytext=(4, 4),
                    textcoords="offset points",
                    fontsize=10.5,
                    color=ln["color"],
                    zorder=6,
                )

        for ry in self._rays:
            d = ry["B"] - ry["A"]
            p0 = ry["A"]
            p1 = ry["B"] + ry["extend"] * d
            if ry["arrow"]:
                arr = mpatches.FancyArrowPatch(
                    (float(p0[0]), float(p0[1])),
                    (float(p1[0]), float(p1[1])),
                    arrowstyle="-|>",
                    mutation_scale=11,
                    linewidth=ry["lw"],
                    linestyle=_resolve_linestyle(ry["style"]),
                    color=ry["color"],
                    zorder=3,
                )
                ax.add_patch(arr)
            else:
                ax.plot(
                    [p0[0], p1[0]],
                    [p0[1], p1[1]],
                    linestyle=_resolve_linestyle(ry["style"]),
                    color=ry["color"],
                    linewidth=ry["lw"],
                    zorder=3,
                )
            if ry["label"]:
                ax.annotate(
                    ry["label"],
                    xy=(float(p1[0]), float(p1[1])),
                    xytext=(4, 4),
                    textcoords="offset points",
                    fontsize=10.5,
                    color=ry["color"],
                    zorder=6,
                )

        for seg in self._segments:
            pA, pB = seg["A"], seg["B"]
            ax.plot(
                [pA[0], pB[0]],
                [pA[1], pB[1]],
                linestyle=_resolve_linestyle(seg["style"]),
                color=seg["color"],
                linewidth=seg["lw"],
                solid_capstyle="round",
                zorder=3.2,
            )
            # Vẽ các vạch ký hiệu đoạn thẳng bằng nhau tại trung điểm
            if seg["ticks"] > 0:
                d = pB - pA
                length = float(np.linalg.norm(d))
                if length > _EPS:
                    u = d / length
                    perp = np.array([-u[1], u[0]], dtype=float)
                    mid = 0.5 * (pA + pB)
                    tick_half = 0.018 * span
                    spacing = 0.015 * span
                    n_t = seg["ticks"]
                    for idx in range(n_t):
                        shift = (idx - 0.5 * (n_t - 1)) * spacing
                        c = mid + shift * u
                        q0 = c - tick_half * perp
                        q1 = c + tick_half * perp
                        ax.plot([q0[0], q1[0]], [q0[1], q1[1]], color=seg["color"], linewidth=1.0, zorder=3.5)

            if seg["label"]:
                mid = 0.5 * (pA + pB)
                if seg["label_offset"] is not None:
                    dx_pt, dy_pt = seg["label_offset"]
                else:
                    d = pB - pA
                    u = d / max(float(np.linalg.norm(d)), _EPS)
                    perp = np.array([-u[1], u[0]], dtype=float)
                    if float(np.dot(perp, mid - scene_centroid)) < 0:
                        perp = -perp
                    dx_pt, dy_pt = float(perp[0] * 10.0), float(perp[1] * 10.0)
                ax.annotate(
                    seg["label"],
                    xy=(float(mid[0]), float(mid[1])),
                    xytext=(dx_pt, dy_pt),
                    textcoords="offset points",
                    fontsize=10.5,
                    ha="center",
                    va="center",
                    color=seg["color"],
                    zorder=6,
                )

        for vec in self._vectors:
            pA, pB = vec["A"], vec["B"]
            arr = mpatches.FancyArrowPatch(
                (float(pA[0]), float(pA[1])),
                (float(pB[0]), float(pB[1])),
                arrowstyle="-|>",
                mutation_scale=12,
                linewidth=vec["lw"],
                color=vec["color"],
                zorder=3.6,
            )
            ax.add_patch(arr)
            if vec["label"]:
                mid = 0.5 * (pA + pB)
                d = pB - pA
                u = d / max(float(np.linalg.norm(d)), _EPS)
                perp = np.array([-u[1], u[0]], dtype=float)
                ax.annotate(
                    vec["label"],
                    xy=(float(mid[0]), float(mid[1])),
                    xytext=(float(perp[0] * 11.0), float(perp[1] * 11.0)),
                    textcoords="offset points",
                    fontsize=11,
                    ha="center",
                    va="center",
                    color=vec["color"],
                    zorder=6,
                )

        # 5. Ký hiệu góc vuông & cung góc
        for ra in self._right_angles:
            v0 = ra["V"]
            s = ra["size"]
            c1 = v0 + s * ra["u"]
            c2 = v0 + s * (ra["u"] + ra["v"])
            c3 = v0 + s * ra["v"]
            ax.plot(
                [c1[0], c2[0], c3[0]],
                [c1[1], c2[1], c3[1]],
                color=ra["color"],
                linewidth=ra["lw"],
                zorder=3.8,
            )

        for am in self._angle_marks:
            v0 = am["V"]
            for k in range(am["arcs"]):
                rk = am["radius"] + k * (0.018 * span)
                arc_patch = mpatches.Arc(
                    (float(v0[0]), float(v0[1])),
                    width=2.0 * rk,
                    height=2.0 * rk,
                    angle=0.0,
                    theta1=am["theta1"],
                    theta2=am["theta2"],
                    edgecolor=am["color"],
                    linewidth=am["lw"],
                    zorder=3.8,
                )
                ax.add_patch(arc_patch)
            if am["label"]:
                r_lbl = am["radius"] + (am["arcs"] - 1) * (0.018 * span) + 0.048 * span
                lx = float(v0[0]) + r_lbl * math.cos(am["mid_rad"])
                ly = float(v0[1]) + r_lbl * math.sin(am["mid_rad"])
                ax.text(lx, ly, am["label"], fontsize=10.5, ha="center", va="center", color=am["color"], zorder=6)

        # 6. Bổ sung góc tia cho điểm nằm trên đoạn thẳng đi qua nó (vd: trực tâm H trên AD, BE)
        #    và góc tiếp tuyến cho các đỉnh nằm trên đường tròn để đẩy nhãn ra ngoài vòng tròn.
        extra_rays: dict[str, list[float]] = {name: list(angs) for name, angs in self._incident_rays.items()}
        for seg in self._segments:
            pA, pB = seg["A"], seg["B"]
            ab = pB - pA
            ab_len2 = float(np.dot(ab, ab))
            if ab_len2 < _EPS:
                continue
            ang_ab = math.atan2(float(ab[1]), float(ab[0]))
            ang_ba = (ang_ab + math.pi) % (2.0 * math.pi)
            for name, rec in self._points.items():
                ap = rec.xy - pA
                t = float(np.dot(ap, ab)) / ab_len2
                if 1e-4 < t < 1.0 - 1e-4:
                    proj = pA + t * ab
                    if float(np.linalg.norm(rec.xy - proj)) <= 1e-4 * math.sqrt(ab_len2):
                        extra_rays[name].extend([ang_ab, ang_ba])
        for cir in self._circles:
            c_xy, r = cir["center"], cir["r"]
            for name, rec in self._points.items():
                vec = rec.xy - c_xy
                dist = float(np.linalg.norm(vec))
                if abs(dist - r) <= max(1e-5, 1e-3 * r):
                    inward = math.atan2(-float(vec[1]), -float(vec[0]))
                    tang1 = (inward + math.pi / 2.0) % (2.0 * math.pi)
                    tang2 = (inward - math.pi / 2.0) % (2.0 * math.pi)
                    extra_rays[name].extend([inward, tang1, tang2])

        # 7. Vẽ chấm đỉnh và nhãn đỉnh tự đẩy tránh đè nét
        for name, rec in self._points.items():
            px, py = float(rec.xy[0]), float(rec.xy[1])
            if rec.show_dot:
                ax.scatter([px], [py], s=18, color=rec.color, zorder=5.5, edgecolors="white", linewidths=0.4)
            if rec.label:
                if rec.label_offset is not None:
                    dx_pt, dy_pt = float(rec.label_offset[0]), float(rec.label_offset[1])
                    ha, va = "center", "center"
                else:
                    out_vec = rec.xy - scene_centroid
                    out_ang = (
                        math.atan2(float(out_vec[1]), float(out_vec[0]))
                        if float(np.linalg.norm(out_vec)) > _EPS
                        else math.pi / 4.0
                    )
                    best_ang = compute_repelled_label_angle(extra_rays.get(name, []), outward_angle=out_ang)
                    dist_pt = 9.5
                    dx_pt = dist_pt * math.cos(best_ang)
                    dy_pt = dist_pt * math.sin(best_ang)
                    ha, va = _alignment_for_angle(best_ang)

                ax.annotate(
                    rec.label,
                    xy=(px, py),
                    xytext=(dx_pt, dy_pt),
                    textcoords="offset points",
                    fontsize=11.5,
                    color="#111111",
                    ha=ha,
                    va=va,
                    zorder=6.5,
                )

        # 8. Cấu hình trục hoặc khung sạch không trục cho hình học Euclid thuần túy
        pad_x = 0.14 * span_x
        pad_y = 0.14 * span_y
        if self._axes_cfg is not None:
            cfg = self._axes_cfg
            ax.set_xlabel(cfg["xlabel"], fontsize=11.5)
            ax.set_ylabel(cfg["ylabel"], fontsize=11.5)
            if cfg["grid"]:
                ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.4, color="#999999", zorder=0)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_linewidth(0.9)
            ax.spines["bottom"].set_linewidth(0.9)
            ax.tick_params(labelsize=10)
            if cfg["xlim"] is not None:
                ax.set_xlim(*cfg["xlim"])
            else:
                ax.set_xlim(xmin - pad_x, xmax + pad_x)
            if cfg["ylim"] is not None:
                ax.set_ylim(*cfg["ylim"])
            else:
                ax.set_ylim(ymin - pad_y, ymax + pad_y)
            use_equal = cfg["equal_aspect"]
            if use_equal is None:
                use_equal = len(self._circles) > 0 or len(self._right_angles) > 0 or len(self._angle_marks) > 0
            if use_equal:
                ax.set_aspect("equal", adjustable="box")
        else:
            ax.set_xlim(xmin - pad_x, xmax + pad_x)
            ax.set_ylim(ymin - pad_y, ymax + pad_y)
            ax.set_aspect("equal", adjustable="box")
            ax.axis("off")

        if has_legend:
            ax.legend(frameon=True, facecolor="white", edgecolor="#CCCCCC", fontsize=10, loc="best")

        if title:
            ax.set_title(title, fontsize=12, pad=10, color="#111111")

        fig.savefig(str(out_path), dpi=dpi, bbox_inches="tight", pad_inches=0.14, facecolor="white")
        plt.close(fig)
        return str(out_path)


# ---------------------------------------------------------------------------
# 2. Động cơ Hình học Không gian 3D với tự phát hiện cạnh khuất (GeometryScene3D)
# ---------------------------------------------------------------------------


def _camera_basis(elev_deg: float, azim_deg: float) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Tính hệ trực chuẩn `(v_right, v_up, v_view)` tương ứng góc nâng `elev` và góc phương vị `azim`."""
    phi = math.radians(elev_deg)
    theta = math.radians(azim_deg)
    v_view = np.array(
        [math.cos(phi) * math.cos(theta), math.cos(phi) * math.sin(theta), math.sin(phi)],
        dtype=float,
    )
    v_right = np.array([-math.sin(theta), math.cos(theta), 0.0], dtype=float)
    v_up = np.cross(v_view, v_right)
    v_up /= max(float(np.linalg.norm(v_up)), _EPS)
    return v_right, v_up, v_view


def _ray_hits_triangle(
    origin: np.ndarray,
    direction: np.ndarray,
    v0: np.ndarray,
    v1: np.ndarray,
    v2: np.ndarray,
    t_min: float = 1e-5,
) -> bool:
    """Thuật toán Möller–Trumbore kiểm tra tia `origin + t*direction` (`t > t_min`) có cắt tam giác."""
    e1 = v1 - v0
    e2 = v2 - v0
    h = np.cross(direction, e2)
    a = float(np.dot(e1, h))
    if abs(a) < _EPS:
        return False
    f = 1.0 / a
    s = origin - v0
    u = f * float(np.dot(s, h))
    if u < -1e-6 or u > 1.0 + 1e-6:
        return False
    q = np.cross(s, e1)
    v = f * float(np.dot(direction, q))
    if v < -1e-6 or u + v > 1.0 + 1e-6:
        return False
    t = f * float(np.dot(e2, q))
    return t > t_min


def _newell_normal(pts3d: Sequence[np.ndarray]) -> np.ndarray:
    """Tính pháp tuyến đa giác phẳng 3D bền vững bằng phương pháp Newell."""
    c = np.mean(pts3d, axis=0)
    n_vec = np.zeros(3, dtype=float)
    k = len(pts3d)
    for i in range(k):
        n_vec += np.cross(pts3d[i] - c, pts3d[(i + 1) % k] - c)
    norm = float(np.linalg.norm(n_vec))
    if norm < _EPS:
        raise ValueError("Mặt đa diện suy biến (các đỉnh thẳng hàng hoặc trùng nhau)")
    return n_vec / norm


@dataclass
class _VertexRecord3D:
    name: str
    xyz: np.ndarray
    label: str
    label_offset: tuple[float, float] | None
    show_dot: bool


class GeometryScene3D:
    """Dựng hình học không gian 3D chuẩn sách giáo khoa với tự động phát hiện cạnh khuất nét đứt."""

    def __init__(self) -> None:
        self._vertices: dict[str, _VertexRecord3D] = {}
        self._faces: list[dict[str, Any]] = []
        self._aux_segments: list[dict[str, Any]] = []
        self._right_angles_3d: list[dict[str, Any]] = []

    def _pt3(self, v: str | Sequence[float] | np.ndarray) -> np.ndarray:
        if isinstance(v, str):
            if v not in self._vertices:
                raise KeyError(f"Không tìm thấy đỉnh 3D '{v}' trong GeometryScene3D")
            return self._vertices[v].xyz.copy()
        arr = np.asarray(v, dtype=float)
        if arr.shape != (3,):
            raise ValueError(f"Tọa độ 3D phải có đúng 3 phần tử, nhận được shape={arr.shape}")
        return arr

    def add_vertex(
        self,
        name: str,
        x: float,
        y: float,
        z: float,
        label: str | None = None,
        label_offset: tuple[float, float] | None = None,
        show_dot: bool = True,
    ) -> tuple[float, float, float]:
        """Thêm một đỉnh không gian `(x, y, z)` có tên và nhãn LaTeX."""
        xyz = np.array([float(x), float(y), float(z)], dtype=float)
        lbl = _format_default_math_label(name) if label is None else label
        self._vertices[name] = _VertexRecord3D(
            name=name,
            xyz=xyz,
            label=lbl,
            label_offset=label_offset,
            show_dot=show_dot,
        )
        return (float(xyz[0]), float(xyz[1]), float(xyz[2]))

    def add_face(
        self,
        vertex_names: Sequence[str],
        facecolor: str | None = "#1F4E79",
        alpha: float = 0.055,
    ) -> GeometryScene3D:
        """Thêm một mặt đa giác khép kín (danh sách >= 3 tên đỉnh theo thứ tự vòng biên)."""
        names = list(vertex_names)
        if len(names) < 3:
            raise ValueError("Mặt đa diện cần ít nhất 3 đỉnh")
        for vn in names:
            if vn not in self._vertices:
                raise KeyError(f"Đỉnh '{vn}' chưa được khai báo trước khi thêm mặt")
        self._faces.append({"vertices": names, "facecolor": facecolor, "alpha": alpha})
        return self

    def _ensure_base_vertices(self, base_vertices: Sequence[Any]) -> list[str]:
        """Chấp nhận danh sách tên đỉnh có sẵn hoặc tuple `(name, x, y[, z])`."""
        names: list[str] = []
        for item in base_vertices:
            if isinstance(item, str):
                if item not in self._vertices:
                    raise KeyError(f"Đỉnh đáy '{item}' chưa được đăng ký")
                names.append(item)
            else:
                if len(item) == 3:
                    nm, x, y = item
                    z = 0.0
                elif len(item) == 4:
                    nm, x, y, z = item
                else:
                    raise ValueError("Mỗi đỉnh đáy phải là tên đỉnh hoặc tuple (name, x, y[, z])")
                self.add_vertex(str(nm), float(x), float(y), float(z))
                names.append(str(nm))
        return names

    def build_pyramid(
        self,
        apex: str | Sequence[Any],
        base_vertices: Sequence[Any],
        height: float | None = None,
        apex_xy: tuple[float, float] | None = None,
        base_face: bool = True,
    ) -> GeometryScene3D:
        """Dựng nhanh hình chóp `S.A_1A_2...A_n` (tự sinh đáy và toàn bộ các mặt bên)."""
        base_names = self._ensure_base_vertices(base_vertices)
        if len(base_names) < 3:
            raise ValueError("Đáy hình chóp cần ít nhất 3 đỉnh")

        if isinstance(apex, str):
            apex_name = apex
            if apex_name not in self._vertices:
                base_pts = np.array([self._vertices[n].xyz for n in base_names], dtype=float)
                base_center = np.mean(base_pts, axis=0)
                h_val = 3.0 if height is None else float(height)
                ax_x, ax_y = apex_xy if apex_xy is not None else (float(base_center[0]), float(base_center[1]))
                self.add_vertex(apex_name, ax_x, ax_y, float(base_center[2]) + h_val)
        else:
            if len(apex) != 4:
                raise ValueError("apex dạng tuple phải có 4 phần tử (name, x, y, z)")
            apex_name = str(apex[0])
            self.add_vertex(apex_name, float(apex[1]), float(apex[2]), float(apex[3]))

        if base_face:
            self.add_face(base_names)
        n = len(base_names)
        for i in range(n):
            self.add_face([apex_name, base_names[i], base_names[(i + 1) % n]])
        return self

    def build_prism(
        self,
        base_vertices: Sequence[Any],
        vector_edge: Sequence[float],
        top_names: Sequence[str] | None = None,
    ) -> GeometryScene3D:
        """Dựng nhanh hình lăng trụ đứng hoặc lăng trụ xiên theo vector cạnh bên `vector_edge`."""
        base_names = self._ensure_base_vertices(base_vertices)
        if len(base_names) < 3:
            raise ValueError("Đáy lăng trụ cần ít nhất 3 đỉnh")
        vec = np.asarray(vector_edge, dtype=float)
        if vec.shape != (3,) or float(np.linalg.norm(vec)) < _EPS:
            raise ValueError("vector_edge phải là vector 3D khác 0")

        t_names: list[str] = []
        for idx, bname in enumerate(base_names):
            tname = top_names[idx] if (top_names and idx < len(top_names)) else f"{bname}'"
            pos = self._vertices[bname].xyz + vec
            self.add_vertex(tname, float(pos[0]), float(pos[1]), float(pos[2]))
            t_names.append(tname)

        self.add_face(base_names)
        self.add_face(t_names)
        n = len(base_names)
        for i in range(n):
            j = (i + 1) % n
            self.add_face([base_names[i], base_names[j], t_names[j], t_names[i]])
        return self

    def add_auxiliary_segment(
        self,
        A: str | Sequence[float],
        B: str | Sequence[float],
        dashed: bool | None = True,
        lw: float = 1.1,
        color: str = "#444444",
        label: str | None = None,
    ) -> GeometryScene3D:
        """Thêm đoạn phụ trợ (đường cao `SH`, đường chéo đáy `AC`/`BD`, giao tuyến).

        Khi `dashed=None`, động cơ tự bắn tia kiểm tra xem trung điểm đoạn có bị che bởi
        mặt trước của khối đa diện hay không để chọn nét đứt/nét liền tự động.
        """
        self._aux_segments.append(
            {
                "A_ref": A,
                "B_ref": B,
                "A": self._pt3(A),
                "B": self._pt3(B),
                "dashed": dashed,
                "lw": lw,
                "color": color,
                "label": label,
            }
        )
        return self

    def mark_right_angle_3d(
        self,
        A: str | Sequence[float],
        V: str | Sequence[float],
        B: str | Sequence[float],
        size: float = 0.22,
        color: str = "#111111",
        lw: float = 1.0,
    ) -> GeometryScene3D:
        """Ký hiệu góc vuông trong không gian 3D tại `V` (chiếu ra hình bình hành phối cảnh chuẩn)."""
        pA, pV, pB = self._pt3(A), self._pt3(V), self._pt3(B)
        u = pA - pV
        v = pB - pV
        nu, nv = float(np.linalg.norm(u)), float(np.linalg.norm(v))
        if nu < _EPS or nv < _EPS:
            raise ValueError("Hai tia tạo góc vuông 3D bị suy biến")
        u /= nu
        v /= nv
        self._right_angles_3d.append({"V": pV, "u": u, "v": v, "size": float(size), "color": color, "lw": lw})
        return self

    # ---- Phân loại mặt & cạnh khuất 3D ----

    def _compute_polyhedron_centroid(self) -> np.ndarray:
        face_vnames = sorted({vn for f in self._faces for vn in f["vertices"]})
        if face_vnames:
            return np.mean([self._vertices[vn].xyz for vn in face_vnames], axis=0)
        if self._vertices:
            return np.mean([rec.xyz for rec in self._vertices.values()], axis=0)
        return np.zeros(3, dtype=float)

    def _analyze_faces(self, v_view: np.ndarray) -> list[dict[str, Any]]:
        """Tính pháp tuyến hướng ra ngoài của từng mặt và xác định mặt nhìn thấy (`front`)."""
        poly_center = self._compute_polyhedron_centroid()
        analyzed: list[dict[str, Any]] = []
        for f in self._faces:
            vnames = f["vertices"]
            pts = [self._vertices[vn].xyz for vn in vnames]
            normal = _newell_normal(pts)
            face_center = np.mean(pts, axis=0)
            # Đảm bảo pháp tuyến luôn hướng RA NGOÀI khối đa diện so với tâm đa diện
            if float(np.dot(normal, face_center - poly_center)) < 0.0:
                normal = -normal
            dot_view = float(np.dot(normal, v_view))
            analyzed.append(
                {
                    "vertices": vnames,
                    "pts": pts,
                    "normal": normal,
                    "center": face_center,
                    "front": dot_view > 1e-9,
                    "facecolor": f["facecolor"],
                    "alpha": f["alpha"],
                }
            )
        return analyzed

    @staticmethod
    def _is_occluded_by_front_faces(
        point_3d: np.ndarray,
        front_faces: Sequence[dict[str, Any]],
        v_view: np.ndarray,
    ) -> bool:
        """Kiểm tra điểm 3D có bị che phía sau ít nhất một mặt hướng về camera hay không."""
        for f in front_faces:
            pts = f["pts"]
            v0 = pts[0]
            for i in range(1, len(pts) - 1):
                if _ray_hits_triangle(point_3d, v_view, v0, pts[i], pts[i + 1]):
                    return True
        return False

    def classify_edges(self, elev: float = 22.0, azim: float = -58.0) -> dict[tuple[str, str], str]:
        """Phân loại toàn bộ cạnh đa diện thành `'solid'` (nhìn thấy) hoặc `'dashed'` (khuất)."""
        _, _, v_view = _camera_basis(elev, azim)
        analyzed = self._analyze_faces(v_view)
        front_faces = [f for f in analyzed if f["front"]]

        edge_to_faces: dict[tuple[str, str], list[dict[str, Any]]] = {}
        for f in analyzed:
            vnames = f["vertices"]
            k = len(vnames)
            for i in range(k):
                u_name, w_name = vnames[i], vnames[(i + 1) % k]
                key = (u_name, w_name) if u_name < w_name else (w_name, u_name)
                edge_to_faces.setdefault(key, []).append(f)

        result: dict[tuple[str, str], str] = {}
        for key, inc_faces in edge_to_faces.items():
            has_front = any(f["front"] for f in inc_faces)
            if not has_front:
                result[key] = "dashed"
            else:
                # Kiểm tra thêm trung điểm cạnh phòng trường hợp khối không lồi tự che khuất
                mid = 0.5 * (self._vertices[key[0]].xyz + self._vertices[key[1]].xyz)
                other_front = [f for f in front_faces if f not in inc_faces]
                if self._is_occluded_by_front_faces(mid, other_front, v_view):
                    result[key] = "dashed"
                else:
                    result[key] = "solid"
        return result

    def render(
        self,
        out_png: str,
        elev: float = 22.0,
        azim: float = -58.0,
        dpi: int = 300,
        figsize: tuple[float, float] = (5.4, 4.6),
        title: str | None = None,
    ) -> str:
        """Chiếu khối hình học 3D theo `(elev, azim)` và xuất PNG 300 DPI chuẩn sách giáo khoa."""
        out_path = Path(out_png)
        if out_path.parent:
            out_path.parent.mkdir(parents=True, exist_ok=True)

        v_right, v_up, v_view = _camera_basis(elev, azim)

        def _proj(p3: np.ndarray) -> np.ndarray:
            return np.array([float(np.dot(p3, v_right)), float(np.dot(p3, v_up))], dtype=float)

        analyzed_faces = self._analyze_faces(v_view)
        front_faces = [f for f in analyzed_faces if f["front"]]
        edge_styles = self.classify_edges(elev=elev, azim=azim)

        fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
        fig.patch.set_facecolor("white")
        ax.set_facecolor("white")

        # 1. Tô bóng nhẹ các mặt hướng về camera theo thứ tự xa -> gần
        front_sorted = sorted(front_faces, key=lambda f: float(np.dot(f["center"], v_view)))
        for f in front_sorted:
            if f["facecolor"] and f["alpha"] > 0:
                pts2 = np.array([_proj(p) for p in f["pts"]], dtype=float)
                patch = mpatches.Polygon(
                    pts2,
                    closed=True,
                    facecolor=f["facecolor"],
                    edgecolor="none",
                    alpha=f["alpha"],
                    zorder=1,
                )
                ax.add_patch(patch)

        # Lưu các tia chiếu 2D tới từng đỉnh để chạy đẩy nhãn đỉnh không đè nét
        incident_2d: dict[str, list[float]] = {name: [] for name in self._vertices}
        proj_map: dict[str, np.ndarray] = {name: _proj(rec.xyz) for name, rec in self._vertices.items()}

        def _record_2d_edge(u_name: str, w_name: str) -> None:
            pu, pw = proj_map[u_name], proj_map[w_name]
            d = pw - pu
            if float(np.linalg.norm(d)) > _EPS:
                ang = math.atan2(float(d[1]), float(d[0]))
                incident_2d[u_name].append(ang)
                incident_2d[w_name].append((ang + math.pi) % (2.0 * math.pi))

        # 2. Vẽ cạnh khuất trước (dashed), sau đó vẽ cạnh phụ trợ, góc vuông 3D, cuối cùng cạnh nhìn thấy (solid)
        for (u_name, w_name), st in edge_styles.items():
            pu, pw = proj_map[u_name], proj_map[w_name]
            _record_2d_edge(u_name, w_name)
            if st == "dashed":
                ax.plot(
                    [pu[0], pw[0]],
                    [pu[1], pw[1]],
                    linestyle=_resolve_linestyle("dashed"),
                    color="#333333",
                    linewidth=1.15,
                    zorder=2,
                )

        for aux in self._aux_segments:
            pA2 = _proj(aux["A"])
            pB2 = _proj(aux["B"])
            if aux["dashed"] is None:
                mid3 = 0.5 * (aux["A"] + aux["B"])
                is_dashed = self._is_occluded_by_front_faces(mid3, front_faces, v_view)
            else:
                is_dashed = bool(aux["dashed"])
            ax.plot(
                [pA2[0], pB2[0]],
                [pA2[1], pB2[1]],
                linestyle=_resolve_linestyle("dashed" if is_dashed else "solid"),
                color=aux["color"],
                linewidth=aux["lw"],
                zorder=2.6 if is_dashed else 4.2,
            )
            # Ghi nhận tia 2D nếu đầu mút là tên đỉnh
            if isinstance(aux["A_ref"], str) and aux["A_ref"] in incident_2d:
                d = pB2 - pA2
                if float(np.linalg.norm(d)) > _EPS:
                    incident_2d[aux["A_ref"]].append(math.atan2(float(d[1]), float(d[0])))
            if isinstance(aux["B_ref"], str) and aux["B_ref"] in incident_2d:
                d = pA2 - pB2
                if float(np.linalg.norm(d)) > _EPS:
                    incident_2d[aux["B_ref"]].append(math.atan2(float(d[1]), float(d[0])))
            if aux["label"]:
                mid2 = 0.5 * (pA2 + pB2)
                ax.annotate(
                    aux["label"],
                    xy=(float(mid2[0]), float(mid2[1])),
                    xytext=(6, 4),
                    textcoords="offset points",
                    fontsize=10.5,
                    color=aux["color"],
                    zorder=6,
                )

        # 3. Ký hiệu góc vuông 3D chiếu thành hình bình hành phối cảnh
        for ra in self._right_angles_3d:
            v0 = ra["V"]
            s = ra["size"]
            c1 = _proj(v0 + s * ra["u"])
            c2 = _proj(v0 + s * (ra["u"] + ra["v"]))
            c3 = _proj(v0 + s * ra["v"])
            ax.plot(
                [c1[0], c2[0], c3[0]],
                [c1[1], c2[1], c3[1]],
                color=ra["color"],
                linewidth=ra["lw"],
                zorder=3.5,
            )

        # 4. Cạnh nhìn thấy nét liền sắc nét
        for (u_name, w_name), st in edge_styles.items():
            if st == "solid":
                pu, pw = proj_map[u_name], proj_map[w_name]
                ax.plot(
                    [pu[0], pw[0]],
                    [pu[1], pw[1]],
                    linestyle="-",
                    color="#111111",
                    linewidth=1.55,
                    solid_capstyle="round",
                    zorder=4.5,
                )

        # Ghi nhận thêm tia 2D cho đỉnh nằm trên phần trong đoạn phụ trợ (vd: tâm O trên AC, BD)
        for aux in self._aux_segments:
            pA2 = _proj(aux["A"])
            pB2 = _proj(aux["B"])
            ab2 = pB2 - pA2
            ab2_len2 = float(np.dot(ab2, ab2))
            if ab2_len2 < _EPS:
                continue
            ang_ab = math.atan2(float(ab2[1]), float(ab2[0]))
            ang_ba = (ang_ab + math.pi) % (2.0 * math.pi)
            for vname, p2 in proj_map.items():
                t = float(np.dot(p2 - pA2, ab2)) / ab2_len2
                if 1e-4 < t < 1.0 - 1e-4:
                    if float(np.linalg.norm(p2 - (pA2 + t * ab2))) <= 1e-3 * math.sqrt(ab2_len2):
                        incident_2d[vname].extend([ang_ab, ang_ba])

        # 5. Chấm đỉnh & nhãn đỉnh tự đẩy trên mặt phẳng chiếu 2D
        all_pts2 = list(proj_map.values())
        if all_pts2:
            arr2 = np.array(all_pts2, dtype=float)
            center2 = np.mean(arr2, axis=0)
            xmin, ymin = float(np.min(arr2[:, 0])), float(np.min(arr2[:, 1]))
            xmax, ymax = float(np.max(arr2[:, 0])), float(np.max(arr2[:, 1]))
        else:
            center2 = np.zeros(2, dtype=float)
            xmin, xmax, ymin, ymax = -1.0, 1.0, -1.0, 1.0

        for name, rec in self._vertices.items():
            p2 = proj_map[name]
            if rec.show_dot:
                ax.scatter([p2[0]], [p2[1]], s=18, color="#111111", zorder=5.5, edgecolors="white", linewidths=0.4)
            if rec.label:
                if rec.label_offset is not None:
                    dx_pt, dy_pt = float(rec.label_offset[0]), float(rec.label_offset[1])
                    ha, va = "center", "center"
                else:
                    out_vec = p2 - center2
                    out_ang = (
                        math.atan2(float(out_vec[1]), float(out_vec[0]))
                        if float(np.linalg.norm(out_vec)) > _EPS
                        else math.pi / 4.0
                    )
                    best_ang = compute_repelled_label_angle(incident_2d.get(name, []), outward_angle=out_ang)
                    dist_pt = 9.5
                    dx_pt = dist_pt * math.cos(best_ang)
                    dy_pt = dist_pt * math.sin(best_ang)
                    ha, va = _alignment_for_angle(best_ang)
                ax.annotate(
                    rec.label,
                    xy=(float(p2[0]), float(p2[1])),
                    xytext=(dx_pt, dy_pt),
                    textcoords="offset points",
                    fontsize=11.5,
                    color="#111111",
                    ha=ha,
                    va=va,
                    zorder=6.5,
                )

        span_x = max(xmax - xmin, 1.0)
        span_y = max(ymax - ymin, 1.0)
        ax.set_xlim(xmin - 0.16 * span_x, xmax + 0.16 * span_x)
        ax.set_ylim(ymin - 0.16 * span_y, ymax + 0.16 * span_y)
        ax.set_aspect("equal", adjustable="box")
        ax.axis("off")

        if title:
            ax.set_title(title, fontsize=12, pad=10, color="#111111")

        fig.savefig(str(out_path), dpi=dpi, bbox_inches="tight", pad_inches=0.14, facecolor="white")
        plt.close(fig)
        return str(out_path)


# ---------------------------------------------------------------------------
# 3. Cơ chế biên dịch TikZ hoặc tự động Fallback sang Matplotlib STIX
# ---------------------------------------------------------------------------


def _detect_tex_engine() -> str | None:
    """Tìm trình biên dịch LaTeX/TikZ sẵn có trong PATH (`pdflatex`, `xelatex`, `tectonic`)."""
    for engine in ("pdflatex", "xelatex", "tectonic"):
        if shutil.which(engine):
            return engine
    return None


def _wrap_standalone_tikz(tikz_code: str) -> str:
    if "\\documentclass" in tikz_code:
        return tikz_code
    return (
        "\\documentclass[border=4pt]{standalone}\n"
        "\\usepackage{tikz}\n"
        "\\usetikzlibrary{arrows.meta,calc,angles,quotes}\n"
        "\\begin{document}\n"
        f"{tikz_code}\n"
        "\\end{document}\n"
    )


def render_tikz_or_fallback(
    tikz_code: str,
    out_png: str,
    fallback_builder: Callable[..., Any] | None = None,
    dpi: int = 300,
) -> dict[str, Any]:
    """Biên dịch mã TikZ sang PNG 300 DPI nếu máy có TeX; ngược lại gọi `fallback_builder`.

    Luôn trả về từ điển thông tin backend `{"png", "backend", "tex_available"}` để luồng báo cáo
    chủ động ghi nhận nguồn sinh hình và không bao giờ gián đoạn khi thiếu TeX Live / MiKTeX.
    """
    out_path = Path(out_png)
    if out_path.parent:
        out_path.parent.mkdir(parents=True, exist_ok=True)

    engine = _detect_tex_engine()
    if engine is not None:
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                tex_file = Path(tmpdir) / "figure.tex"
                pdf_file = Path(tmpdir) / "figure.pdf"
                tex_file.write_text(_wrap_standalone_tikz(tikz_code), encoding="utf-8")

                if engine == "tectonic":
                    cmd = [engine, str(tex_file), "--outdir", tmpdir]
                else:
                    cmd = [engine, "-interaction=nonstopmode", "-halt-on-error", "-output-directory", tmpdir, str(tex_file)]

                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=30, check=False)
                if proc.returncode == 0 and pdf_file.is_file():
                    import fitz  # PyMuPDF

                    with fitz.open(str(pdf_file)) as pdf_doc:
                        pix = pdf_doc[0].get_pixmap(dpi=dpi, alpha=False)
                        pix.save(str(out_path))
                    return {"png": str(out_path), "backend": engine, "tex_available": True}
        except Exception:
            # Nếu biên dịch TeX gặp lỗi cú pháp/timeout mà có fallback_builder thì chuyển mượt xuống Matplotlib
            if fallback_builder is None:
                raise

    if fallback_builder is None:
        raise RuntimeError(
            "Không tìm thấy trình biên dịch TeX (pdflatex/xelatex/tectonic) và chưa truyền fallback_builder"
        )

    fallback_builder(str(out_path), dpi=dpi)
    return {
        "png": str(out_path),
        "backend": "matplotlib_stix_fallback",
        "tex_available": False,
    }


# ---------------------------------------------------------------------------
# 4. Hai hàm dựng hình mẫu sẵn dùng cho kiểm thử & templates_gallery
# ---------------------------------------------------------------------------


def build_demo_euclidean_2d(out_png: str, dpi: int = 300) -> str:
    """Dựng hình mẫu Euclid 2D: tam giác nhọn nội tiếp đường tròn (O, R), trực tâm H, đường cao và góc α."""
    scene = GeometryScene2D()
    scene.add_point("A", 1.35, 3.65)
    scene.add_point("B", 0.0, 0.0)
    scene.add_point("C", 4.6, 0.0)

    O_xy, R = scene.circumcircle("A", "B", "C")
    scene.add_point("O", O_xy[0], O_xy[1])
    scene.orthocenter("A", "B", "C", name="H")
    scene.perpendicular_foot("A", "B", "C", name="D")
    scene.perpendicular_foot("B", "A", "C", name="E")

    scene.add_polygon(["A", "B", "C"], facecolor="#1F4E79", alpha=0.07)
    scene.add_circle("O", R, style="solid", lw=1.15, color="#1F4E79")
    scene.add_segment("A", "B", lw=1.45)
    scene.add_segment("B", "C", lw=1.45)
    scene.add_segment("C", "A", lw=1.45)
    scene.add_segment("A", "D", style="dashed", lw=1.1, color="#333333")
    scene.add_segment("B", "E", style="dashed", lw=1.1, color="#333333")
    scene.add_segment("O", "A", style="dotted", lw=1.0, color="#1F4E79", label="$R$")

    scene.mark_right_angle("A", "D", "C", size=0.25)
    scene.mark_right_angle("B", "E", "A", size=0.25)
    scene.mark_angle("A", "C", "B", label=r"$\alpha$", radius=0.62, arcs=1, color="#1F4E79")

    return scene.render(out_png, dpi=dpi, figsize=(5.6, 4.6))


def build_demo_pyramid_3d(out_png: str, dpi: int = 300) -> str:
    """Dựng hình mẫu không gian 3D: hình chóp S.ABCD đáy vuông có SA vuông góc đáy và cạnh khuất nét đứt."""
    scene = GeometryScene3D()
    base = [
        ("A", 0.0, 0.0, 0.0),
        ("B", 3.0, 0.0, 0.0),
        ("C", 3.0, 3.0, 0.0),
        ("D", 0.0, 3.0, 0.0),
    ]
    scene.build_pyramid(("S", 0.0, 0.0, 3.4), base)

    # Tâm O của đáy hình vuông (giao điểm hai đường chéo AC và BD)
    scene.add_vertex("O", 1.5, 1.5, 0.0)
    scene.add_auxiliary_segment("A", "C", dashed=True, lw=1.0, color="#555555")
    scene.add_auxiliary_segment("B", "D", dashed=True, lw=1.0, color="#555555")
    scene.add_auxiliary_segment("S", "O", dashed=True, lw=1.05, color="#1F4E79")

    # Hai ký hiệu góc vuông 3D tại A biểu diễn SA ⊥ AB và SA ⊥ AD => SA ⊥ (ABCD)
    scene.mark_right_angle_3d("S", "A", "B", size=0.34, color="#111111")
    scene.mark_right_angle_3d("S", "A", "D", size=0.34, color="#444444")

    return scene.render(out_png, elev=23.0, azim=-72.0, dpi=dpi, figsize=(5.4, 4.6))


__all__ = [
    "GeometryScene2D",
    "GeometryScene3D",
    "build_demo_euclidean_2d",
    "build_demo_pyramid_3d",
    "compute_repelled_label_angle",
    "render_tikz_or_fallback",
]
