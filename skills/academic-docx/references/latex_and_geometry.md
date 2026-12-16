# Hướng dẫn LaTeX sang Word OMML & Động cơ Hình học 2D/3D

Tài liệu này mô tả đầy đủ cách sử dụng hai mô-đun toán học và hình học nâng cao trong `academic-docx-studio`:

- `scripts/latex_omml.py`: Trình biên dịch chuỗi LaTeX sang công thức Word nguyên bản (ECMA-376 OMML, font `Cambria Math`), có kiểm định cấu trúc XML tự động.
- `scripts/geometry_plots.py`: Động cơ dựng hình Hình học Euclid/Giải tích 2D (`GeometryScene2D`), Hình học Không gian 3D tự phát hiện cạnh khuất nét đứt (`GeometryScene3D`), và bộ điều phối biên dịch TikZ có cơ chế dự phòng (`render_tikz_or_fallback`).

---

## 1. Biên dịch LaTeX sang OMML (`scripts/latex_omml.py`)

### 1.1. Các hàm API chính

| Hàm | Tham số chính | Kết quả & Mục đích |
| :--- | :--- | :--- |
| `latex_to_omml(latex_str, display=False, size_pt=12)` | Chuỗi LaTeX, chế độ hiển thị, cỡ chữ (pt) | Trả về `<m:oMath>` (`display=False`) hoặc `<m:oMathPara>` (`display=True`). |
| `latex_to_omml_children(latex_str, display=False, size_pt=12)` | Chuỗi LaTeX, chế độ, cỡ chữ | Trả về `list[etree._Element]` để ghép trực tiếp vào `("m", ...)` của `omml_builder.add_body_para`. |
| `add_latex_math_para(doc, latex_str, space_before=3, space_after=6, keep_with_next=False, equation_number=None, size_pt=12)` | Tài liệu `Document`, LaTeX, số phương trình (vd `"(1.1)"`) | Chèn công thức căn giữa; nếu có `equation_number`, dựng bảng không viền 3 cột `[đệm | công thức OMML | số phương trình căn phải]` với đủ 4 nhóm font `set_rfonts_all`. |
| `parse_inline_latex_segments(text_with_dollars, size_pt=12)` | Văn xuôi chứa `$...$` và `\$` | Tách thành danh sách `str` và `("m", omml_children)` truyền thẳng cho `add_body_para`. Tự giữ nguyên `\$` thành ký tự `$`. |
| `validate_omml_tree(el)` | Phần tử XML OMML hoặc đoạn/tài liệu | Trả về `(is_valid: bool, errors: list[str])` kiểm tra mọi lỗi cấu trúc Word. |

### 1.2. Cú pháp LaTeX được hỗ trợ

| Nhóm cú pháp | Ví dụ LaTeX | Phần tử OMML đầu ra |
| :--- | :--- | :--- |
| Phân số | `\frac{a}{b}`, `\dfrac{a}{b}`, `\tfrac{a}{b}`, `\sfrac{a}{b}`, `\binom{n}{k}` | `<m:f>` (`bar`, `skw`, `noBar`) |
| Căn thức | `\sqrt{x}`, `\sqrt[3]{x^2 + 1}` | `<m:rad>` với `<m:degHide val="1"/>` hoặc `val="0"` kèm `<m:deg>` |
| Mũ & Chỉ số | `x_i`, `x^{2}`, `x_{i,j}^{(k)}`, `A^T`, `P^{-1}`, `f'(x)` | `<m:sSub>`, `<m:sSup>`, `<m:sSubSup>` (hỗ trợ lồng nhiều cấp) |
| Toán tử lớn | `\sum_{i=1}^{n} x_i`, `\prod`, `\int_0^1 f(x)\,dx`, `\iint`, `\oint`, `\bigcup`, `\bigcap` | `<m:nary>` đầy đủ `chr`, `limLoc`, `sub`, `sup`, `e` |
| Giới hạn dưới | `\lim_{x \to 0} \frac{\sin x}{x}`, `\max_{x \in S}`, `\min_i`, `\sup`, `\inf` | `<m:limLow>` (và `<m:limUpp>` nếu có cận trên) |
| Ma trận chuẩn | `\begin{pmatrix}...\end{pmatrix}`, `bmatrix`, `vmatrix`, `Vmatrix`, `Bmatrix`, `matrix` | `m_mat` / `m_grid` co giãn theo chiều cao hàng |
| Hệ phương trình | `\begin{cases} x^2 & \text{khi } x \ge 0 \\ -x & \text{khi } x < 0 \end{cases}` | `m_cases` (ngoặc `{` co giãn, căn trái) |
| Ma trận mở rộng | `\begin{array}{ccc|c} 1 & 0 & 2 & 3 \\ 0 & 1 & -1 & 4 \end{array}` | Tự tách cột theo `|` sang `m_aug` (`sepChr="|"`); không bọc ngoặc đôi khi đặt trong `\left(...\right)` |
| Ngoặc co giãn | `\left( ... \right)`, `\left[ ... \right]`, `\left\{ ... \right\}`, `\left\| ... \right\|`, `\left\langle ... \right\rangle`, `\left. ... \right|`, `\middle|` | `<m:d>` luôn bọc 2 lớp `[[...]]` cho nội dung đơn để tránh chèn `|` ngoài ý muốn |
| Dấu mũ & Vector | `\hat{\beta}_1`, `\widehat{y}`, `\bar{x}`, `\overline{AB}`, `\vec{v}`, `\overrightarrow{AB}`, `\tilde{x}`, `\dot{x}`, `\ddot{x}` | `<m:acc>` (`\hat`, `\vec`, `\bar`, `\tilde`, `\dot`, `\ddot`) và `<m:bar>` (`\overline`, `\underline`) |
| Hàm & Kiểu chữ | `\sin, \cos, \tan, \ln, \log, \exp, \det, \rank, \dim, \ker, \tr, \text{...}, \mathrm{...}, \mathbf{...}, \boldsymbol{...}` | `<m:nor/>` đứng thẳng hoặc in đậm / đậm nghiêng đúng chuẩn |
| Tập số & Ký hiệu | `\mathbb{R,N,Z,Q,C}`, `\alpha`..`\omega`, `\Gamma`..`\Omega`, `\varepsilon`, `\varphi`, `\le, \ge, \neq, \approx, \equiv, \pm, \times, \cdot, \partial, \nabla, \infty, \in, \subset, \forall, \exists, \to, \Rightarrow, \iff, \perp, \parallel, \angle, \triangle, ^\circ` | Ký tự Unicode toán học chuẩn tương thích `Cambria Math` |

### 1.3. Cơ chế fallback an toàn & kiểm định XML

- Khi gặp macro chưa khai báo (ví dụ `\customop`) hoặc dấu ngoặc thiếu cặp đóng, trình phân tích ghi cảnh báo qua `logging` và xuất chữ thẳng gọn thay vì ném ngoại lệ làm gián đoạn quá trình tạo báo cáo.
- Mọi phần tử nhạy cảm (`sSup`, `sSub`, `sSubSup`, `rad`, `f`, `nary`, `acc`, `bar`, `limLow`, `d`) luôn được bảo vệ chống thẻ `<m:e/>` rỗng và có thể xác nhận lại bằng `validate_omml_tree(el)`.

### 1.4. Chuẩn ký hiệu toán học ISO 80000-2

Khi soạn thảo công thức trong báo cáo kỹ thuật và khoa học, nên giữ nhất quán theo ISO 80000-2:

1. **Biến vô hướng & chữ Hy Lạp thường** (`x`, `y`, `\alpha`, `\beta`, `\theta`): **in nghiêng** (`style="i"`).
2. **Hằng số toán học & toán tử chuẩn** (`\sin`, `\cos`, `\ln`, `\exp`, `\det`, `\lim`, `\mathrm{d}`, `\mathrm{e}`, `\mathrm{i}`): **in đứng** (`<m:nor/>`, `style="p"`).
3. **Chữ Hy Lạp hoa** (`\Delta`, `\Sigma`, `\Omega`): **in đứng** (`style="p"`).
4. **Vector và ma trận** (`\mathbf{x}`, `\mathbf{A}`, `\boldsymbol{\beta}`): **in đậm** (đứng hoặc đậm nghiêng tùy quy ước ngành).
5. **Dấu trừ toán học**: luôn chuyển `-` ASCII thành ký tự trừ toán học `−` (`U+2212`) để cân đối với dấu `+` và `=`.
6. **Không dùng toán tử lập trình thô trong văn xuôi**: dùng `\neq`, `\le`, `\ge`, `\to` trong công thức thay cho `!=`, `<=`, `>=`, `->`.

### 1.5. Ví dụ nhúng LaTeX vào tài liệu `.docx`

```python
from docx import Document
from omml_builder import add_body_para
from latex_omml import add_latex_math_para, parse_inline_latex_segments

doc = Document()

# Văn xuôi trộn công thức nội tuyến (giữ nguyên \$100 là ký tự tiền tệ)
segs = parse_inline_latex_segments(
    r"Chi phí thử nghiệm là \$100 cho đường tròn $x^2 + y^2 = r^2$ trong $\mathbb{R}^2$."
)
add_body_para(doc, segs)

# Công thức hiển thị căn giữa có số phương trình căn phải (1.1)
add_latex_math_para(
    doc,
    r"\hat{\beta}_1 = \frac{\sum_{i=1}^{n}(x_i - \bar{x})(y_i - \bar{y})}{\sum_{i=1}^{n}(x_i - \bar{x})^2}",
    equation_number="(1.1)",
)
```

---

## 2. Động cơ Hình học 2D (`GeometryScene2D`)

`GeometryScene2D` tính toàn bộ tọa độ bằng đại số vector chuẩn xác (sai số số học dấu phẩy động `< 1e-12`), sử dụng font toán `STIX` (`rcParams["mathtext.fontset"] = "stix"`) kết hợp `Times New Roman` để chữ tiếng Việt không bị lỗi dấu và ký hiệu toán khớp hoàn toàn với công thức trong Word.

### 2.1. Phép dựng hình hình học chính xác

Mọi phương thức đều chấp nhận **tên điểm đã đăng ký** (`"A"`) hoặc **bộ tọa độ** `(x, y)`:

- `add_point(name, x, y, label=None, label_offset=None, show_dot=True)`
- `midpoint(A, B, name=None)`
- `perpendicular_foot(P, A, B, name=None)` — hình chiếu vuông góc từ `P` xuống đường thẳng `AB`.
- `intersection_line_line(A, B, C, D, name=None)` — giao điểm duy nhất của `AB` và `CD`.
- `intersection_line_circle(A, B, center, r)` — trả về 0, 1 hoặc 2 giao điểm.
- `intersection_circle_circle(c1, r1, c2, r2)` — trả về 0, 1 hoặc 2 giao điểm.
- `circumcircle(A, B, C) -> (O, R)` — tâm và bán kính đường tròn ngoại tiếp.
- `incircle(A, B, C) -> (I, r)` — tâm và bán kính đường tròn nội tiếp.
- `centroid(A, B, C, name=None)` — trọng tâm tam giác.
- `orthocenter(A, B, C, name=None)` — trực tâm tam giác (dùng đồng nhất thức Euler $H = A + B + C - 2O$).
- `tangent_points(P, center, r)` — hai tiếp điểm kẻ từ điểm ngoài `P` tới đường tròn `(center, r)`.
- `convex_hull_polygon(points)` — danh sách đỉnh bao lồi ngược chiều kim đồng hồ qua `scipy.spatial.ConvexHull`.

### 2.2. Đối tượng vẽ & Đồ thị giải tích

- Hình học Euclid: `add_segment(..., style="solid"|"dashed"|"dotted", ticks=0, label=None)`, `add_line`, `add_ray`, `add_vector`, `add_polygon(..., facecolor, alpha, hatch)`, `add_circle`, `add_arc`, `mark_right_angle(A, V, B, size=0.28)`, `mark_angle(A, V, B, label=None, radius=0.45, arcs=1)`.
- Giải tích & đồ thị: `enable_axes(xlabel="$x$", ylabel="$y$", grid=True)`, `add_function_curve(fn, xlim, label=None, style="solid")`, `shade_between(x, y1, y2, label=None)`.
- Xuất ảnh: `render(out_png, dpi=300, figsize=(5.6, 4.4), title=None) -> str`.

### 2.3. Thuật toán tự động đẩy nhãn đỉnh (Angular Label Repulsion)

Khi `label_offset=None`, động cơ thu thập toàn bộ góc của các tia nối tới đỉnh đó (đoạn thẳng đi tới hoặc đi xuyên qua đỉnh, vector, cạnh đa giác, cung góc, ô góc vuông và tiếp tuyến đường tròn đi qua đỉnh), sắp xếp góc trên $[0, 2\pi)$ và đặt nhãn dọc theo phân giác của **khe góc trống lớn nhất**. Nếu có hai khe xấp xỉ nhau (ví dụ điểm nằm giữa một cạnh), thuật toán ưu tiên phía hướng ra ngoài tâm hình vẽ.

---

## 3. Động cơ Hình học Không gian 3D (`GeometryScene3D`)

`GeometryScene3D` chiếu khối đa diện theo góc nhìn `(elev, azim)` (mặc định `elev=22.0, azim=-58.0`) và tự động phân loại nét vẽ chuẩn sách giáo khoa:

1. Tính tâm khối đa diện và pháp tuyến hướng ra ngoài $\mathbf{n}_f$ cho từng mặt bằng phương pháp Newell.
2. Xác định mặt nhìn thấy ($\mathbf{n}_f \cdot \mathbf{v}_{\text{view}} > 0$) và mặt khuất ($\le 0$).
3. Mọi cạnh chỉ thuộc các mặt khuất hoặc bị che khuất bởi mặt trước (kiểm tra bằng tia Möller–Trumbore) được tự động vẽ **nét đứt (`dashed`)**; cạnh nhìn thấy vẽ **nét liền (`solid`)**.
4. Nhãn đỉnh trên mặt phẳng chiếu 2D tiếp tục đi qua bộ đẩy nhãn góc tự động để không đè lên cạnh khối.

### Các phương thức chính

- `add_vertex(name, x, y, z, label=None)` và `add_face(vertex_names)`
- `build_pyramid(apex, base_vertices, height=None)` — dựng nhanh hình chóp `S.ABCD`.
- `build_prism(base_vertices, vector_edge)` — dựng nhanh lăng trụ đứng hoặc lăng trụ xiên.
- `add_auxiliary_segment(A, B, dashed=True)` — vẽ đường cao `SH`, đường chéo đáy, giao tuyến (đặt `dashed=None` để tự kiểm tra che khuất 3D).
- `mark_right_angle_3d(A, V, B, size=0.22)` — vẽ ký hiệu góc vuông 3D chiếu thành hình bình hành phối cảnh.
- `classify_edges(elev=22.0, azim=-58.0)` — trả về ánh xạ `(u, v) -> "solid" | "dashed"` phục vụ kiểm định.
- `render(out_png, elev=22.0, azim=-58.0, dpi=300, figsize=(5.4, 4.6)) -> str`.

---

## 4. Biên dịch TikZ và Cơ chế Fallback (`render_tikz_or_fallback`)

```python
from geometry_plots import build_demo_pyramid_3d, render_tikz_or_fallback

result = render_tikz_or_fallback(
    tikz_code=r"\begin{tikzpicture}\draw (0,0) -- (2,0) -- (1,2) -- cycle;\end{tikzpicture}",
    out_png="pyramid_3d.png",
    fallback_builder=build_demo_pyramid_3d,
    dpi=300,
)
# Khi máy không có pdflatex/xelatex/tectonic:
# result == {"png": "pyramid_3d.png", "backend": "matplotlib_stix_fallback", "tex_available": False}
```

- Nếu máy có cài `pdflatex`, `xelatex` hoặc `tectonic`, hàm tự bọc khung `standalone`, biên dịch ra PDF và xuất PNG 300 DPI qua PyMuPDF (`fitz`).
- Nếu không có trình biên dịch TeX (hoặc mã TikZ gặp lỗi biên dịch), hàm tự chuyển mượt sang `fallback_builder(out_png, dpi=dpi)` để luồng dựng báo cáo luôn hoàn tất với ảnh 300 DPI đồng bộ font STIX.
- Hai hình mẫu dựng sẵn `build_demo_euclidean_2d(out_png, dpi=300)` và `build_demo_pyramid_3d(out_png, dpi=300)` có thể gọi trực tiếp từ `templates_gallery.py` hoặc dùng làm khuôn mẫu cho các bài toán hình học thực tế.
