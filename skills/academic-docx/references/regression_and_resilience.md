# Hồi quy Tuyến tính, Chẩn đoán Thống kê, Dự phòng Tự động & Kiểm chứng Chéo

Tài liệu này mô tả cơ sở toán học, ngưỡng diễn giải chẩn đoán và quy trình vận hành cho hai module lõi:
- `scripts/regression_engine.py`: động cơ hồi quy tuyến tính/đa thức/đa biến, chẩn đoán giả định OLS, kiểm định chéo (LOOCV & K-Fold), mô hình dự phòng tự động và vẽ đồ thị STIX 300 DPI.
- `scripts/resilience.py`: cơ chế thử lại lùi theo hàm mũ, thao tác nguyên tử trên tệp `.docx`, bảo vệ Word COM và bộ kiểm chứng chéo độc lập `CrossVerifier`.

---

## 1. Động cơ hồi quy tuyến tính & đa thức (`regression_engine.py`)

### 1.1 Khớp mô hình OLS ổn định số học
Hàm `fit_regression(x, y, degree=1, feature_names=None, alpha=0.05, enable_fallback=True)` hỗ trợ hai dạng dữ liệu đầu vào:
- **Hồi quy đơn hoặc đa thức bậc `degree`** khi `x` có 1 chiều: ma trận thiết kế $X$ gồm các cột $[1, x, x^2, \dots, x^d]$ với kích thước $n \times (d + 1)$.
- **Hồi quy đa biến** khi `x` có 2 chiều kích thước $(n, k)$ với `degree=1`: ma trận thiết kế $X = [1, x_1, \dots, x_k]$.

Thay vì nghịch đảo trực tiếp ma trận $(X^T X)^{-1}$ dễ mất chữ số có nghĩa khi chỉ số điều kiện lớn, động cơ giải bài toán bình phương tối thiểu bằng phân rã SVD thông qua `scipy.linalg.lstsq`. Ma trận hiệp phương sai ước lượng và đường chéo ma trận chiếu Hat $h_{ii}$ cũng được tính trực tiếp từ phân rã SVD $X = U \Sigma V^T$:

$$h_{ii} = \sum_{j:\, \sigma_j > \text{tol}} U_{ij}^2, \qquad \widehat{\operatorname{Cov}}(\hat{\beta}) = s^2 (X^T X)^+, \qquad s^2 = \frac{\text{SSE}}{n - p}$$

Quy ước các chỉ số đánh giá chất lượng khớp:
- Tổng bình phương: $\text{SST} = \sum (y_i - \bar{y})^2$, $\text{SSR} = \sum (\hat{y}_i - \bar{y})^2$, $\text{SSE} = \sum (y_i - \hat{y}_i)^2$ thỏa mãn $\text{SST} = \text{SSR} + \text{SSE}$.
- Sai số chuẩn hóa theo mẫu: $\text{RMSE} = \sqrt{\text{SSE} / n}$ (nhất quán với `loocv_rmse`, `kfold_rmse_mean` và các mô hình dự phòng), $\text{MAE} = \frac{1}{n}\sum |e_i|$.
- Tiêu chuẩn thông tin theo hàm hợp lý chuẩn Gaussian ($k = p + 1$ gồm $p$ hệ số hồi quy và $\sigma^2$):
  $$\text{AIC} = -2\ell + 2(p + 1), \qquad \text{BIC} = -2\ell + (p + 1)\ln n$$
- Chuỗi tóm tắt chuẩn APA 7 JARS (`result.apa_jars_summary`), ví dụ:
  `F(1, 8) = 124.50, p < .001, R^2 = .940, Adj. R^2 = .932, RMSE = 0.214`.

### 1.2 Nghiệm phân số chính xác & xuất LaTeX sạch
Với bài toán cỡ vừa và nhỏ ($n \le 30$ và $p \le 5$), động cơ tự động chuyển dữ liệu sang `fractions.Fraction` và giải phương trình chuẩn $(X^T X)\hat{\beta} = X^T y$ bằng phép khử Gauss-Jordan có chọn phần tử trụ trên trường $\mathbb{Q}$. Trường `result.exact_latex_steps` cung cấp bốn chuỗi LaTeX sạch tương thích trực tiếp với `scripts/latex_omml.py`:
- `xtx_latex`: ma trận $X^T X$ dạng `\begin{pmatrix}...\end{pmatrix}`.
- `xty_latex`: vector cột $X^T y$.
- `beta_latex`: vector nghiệm chính xác $\hat{\beta}$.
- `equation_latex`: phương trình hồi quy $\hat{y} = \hat{\beta}_0 + \hat{\beta}_1 x + \dots$ (khi $n > 30$ hoặc $p > 5$, trường này tự chuyển sang dạng thập phân làm tròn 4 chữ số để báo cáo vẫn chèn được công thức).

### 1.3 Dự báo, khoảng tin cậy (CI), khoảng dự báo (PI) & ngoại suy
Phương thức `result.predict(x_new, alpha=0.05)` tính đồng thời:
- **Sai số chuẩn của giá trị trung bình**: $\text{SE}_{\text{mean}}(x_0) = \sqrt{s^2 h_0}$ với $h_0 = x_0^T (X^T X)^+ x_0$, tạo khoảng tin cậy $(1-\alpha)$ CI.
- **Sai số chuẩn của quan sát đơn lẻ mới**: $\text{SE}_{\text{pred}}(x_0) = \sqrt{s^2 (1 + h_0)}$, tạo khoảng dự báo $(1-\alpha)$ PI luôn rộng hơn CI khi $s^2 > 0$.
- **Cờ phát hiện ngoại suy (`is_extrapolation`)**: gán `True` nếu điểm $x_0$ rơi ra ngoài miền quan sát $[\min(x), \max(x)]$ trên bất kỳ biến gốc nào, hoặc có đòn bẩy vượt ngưỡng $h_0 > 2p/n$. Khi cờ này bật, báo cáo cần nêu rõ giới hạn độ tin cậy của dự báo ngoài miền.

### 1.4 So sánh bậc mô hình & vẽ đồ thị chẩn đoán
- `compare_regression_models(x, y, degrees=(1, 2, 3))`: khớp lần lượt từng bậc, tổng hợp bảng gồm `degree`, `sse`, `r2`, `adj_r2`, `aic`, `bic`, `loocv_rmse`, `q2`, `kfold_rmse_mean`; trả về `best_degree_by_loocv`, `best_degree_by_bic` và danh sách `overfitting_warnings` khi $R^2$ mẫu tăng nhưng `loocv_rmse` xấu đi hoặc $Q^2 < 0$.
- `plot_regression_diagnostics(result, out_png, dpi=300, xlabel=..., ylabel=...)`: xuất ảnh PNG 300 DPI dùng hệ font STIX sạch gồm hai khung:
  1. Khung trái: dữ liệu quan sát, đường khớp OLS, dải tin cậy 95% CI tô mờ, biên dự báo 95% PI nét đứt và đường dự phòng Robust Huber (nếu được kích hoạt).
  2. Khung phải: biểu đồ `Residuals vs Fitted` kèm đường tham chiếu 0, dải $\pm 2s$ và nhãn nổi bật cho các điểm có Cook's D cao.

---

## 2. Bảng diễn giải chẩn đoán thống kê & kiểm định chéo

| Chỉ số / Kiểm định | Khóa trong `result` | Ngưỡng tham chiếu | Ý nghĩa thống kê & hướng xử lý |
| :--- | :--- | :--- | :--- |
| **Shapiro-Wilk** | `diagnostics["shapiro_stat"]`, `shapiro_p` | $p \ge 0.05$: đạt; $p < 0.05$: cảnh báo | Kiểm định giả định phân phối chuẩn của phần dư. Nếu $p < 0.05$, cần kiểm tra ngoại lai hoặc phép biến đổi biến $y$. |
| **Durbin-Watson** | `diagnostics["durbin_watson"]` | $1.5 \le DW \le 2.5$: đạt | Kiểm tra tự tương quan phần dư bậc 1 ($DW \approx 2$ là độc lập; $< 1.5$ gợi ý tự tương quan dương; $> 2.5$ gợi ý tự tương quan âm). |
| **Breusch-Pagan** | `diagnostics["breusch_pagan_lm"]`, `breusch_pagan_p` | $p \ge 0.05$: đạt; $p < 0.05$: cảnh báo | Kiểm định phương sai sai số thay đổi (phiên bản studentized Koenker $LM = n R^2_{\text{aux}}$). Nếu vi phạm, sai số chuẩn OLS truyền thống có thể bị lệch. |
| **Đòn bẩy Hat ($h_{ii}$)** | `diagnostics["leverage"]` | $h_{ii} > 2p/n$: đòn bẩy cao | Đo mức độ cô lập của điểm $x_i$ trong không gian biến độc lập; điểm có đòn bẩy cao có khả năng kéo lệch mạnh đường hồi quy. |
| **Phần dư Studentized ngoài** | `diagnostics["studentized_residuals"]` | $|r_{\text{stud}, i}| > 3$: ngoại lai | Chuẩn hóa phần dư sau khi loại bỏ chính điểm thứ $i$ khỏi ước lượng phương sai, nhạy hơn phần dư chuẩn hóa nội bộ trên mẫu nhỏ. |
| **Khoảng cách Cook ($D_i$)** | `diagnostics["cooks_distance"]`, `max_cooks_d`, `outlier_indices` | $D_i > 4/n$: điểm ảnh hưởng mạnh | Kết hợp cả sai số phần dư và đòn bẩy $h_{ii}$. Điểm vượt ngưỡng $4/n$ làm thay đổi đáng kể vector hệ số $\hat{\beta}$ nếu bị loại bỏ. |
| **VIF & Chỉ số điều kiện** | `diagnostics["vif"]`, `max_vif`, `condition_number` | $\text{VIF} \le 10$ và $\kappa(X) \le 10^8$: ổn định | $\text{VIF}_j = 1 / (1 - R_j^2)$ đo đa cộng tuyến của biến $j$. Khi $\max \text{VIF} > 10$ hoặc $\kappa(X) > 10^8$, sai số chuẩn bị phồng to và dấu hệ số thiếu ổn định. |
| **LOOCV (Ma trận Hat)** | `cv_metrics["press"]`, `loocv_rmse`, `loocv_mae`, `q2` | $Q^2$ gần $R^2$ là tốt; $Q^2 < 0$ là quá khớp | Tính chính xác phần dư dự báo ngoài mẫu qua công thức đóng $e_{i,(-i)} = e_i / (1 - h_{ii})$ với $Q^2 = 1 - \text{PRESS}/\text{SST}$. |
| **$K$-Fold CV** | `cv_metrics["k_folds"]`, `kfold_rmse_mean`, `kfold_rmse_std`, `kfold_r2_mean` | `kfold_rmse_mean` thấp & độ lệch chuẩn nhỏ | Chia tập dữ liệu ngẫu nhiên cố định hạt giống (`random_state=42`, tối đa 5 fold bảo đảm mỗi tập huấn luyện có ít nhất $p$ điểm). |

---

## 3. Cơ chế mô hình dự phòng tự động (`fallback_models`)

Khi `enable_fallback=True`, động cơ không dừng lại ở việc in cảnh báo mà tự động khớp mô hình thay thế và ghi giải thích tiếng Việt vào `result.warnings`:

1. **Nhánh phát hiện ngoại lai ($\max D_i > 4/n$ hoặc $\max |r_{\text{stud}}| > 3$)**:
   - **Huber (`fallback_models["huber"]`)**: dùng `HuberRegressor` (chuẩn hóa đặc trưng nội bộ rồi hoàn quy hệ số về thang đo gốc) để giảm trọng số các phần dư lớn theo hàm tổn thất tuyến tính ngoài vùng ngưỡng, giữ nguyên độ hiệu quả trên các điểm sạch.
   - **RANSAC (`fallback_models["ransac"]`)**: dùng `RANSACRegressor(random_state=42)` bọc trong khối `try/except` an toàn cho mẫu nhỏ, lưu thêm `inlier_count` và `inlier_mask` để báo cáo rõ tỷ lệ dữ liệu đồng thuận.
2. **Nhánh phát hiện đa cộng tuyến / điều kiện xấu ($\max \text{VIF} > 10$ hoặc $\kappa(X) > 10^8$)**:
   - **RidgeCV (`fallback_models["ridge"]`)**: chuẩn hóa từng biến về trung bình 0, độ lệch chuẩn 1 rồi chọn tham số phạt $\alpha \in [10^{-4}, 10^4]$ tối ưu bằng kiểm định chéo tổng quát (GCV), sau đó quy đổi lại vector hệ số về đơn vị gốc và lưu `alpha`, `coefficients`, `rmse`, `r2`.

**Khuyến nghị trình bày trong báo cáo**: luôn báo cáo kết quả OLS chuẩn trước, nêu rõ kiểm định chẩn đoán nào bị vi phạm, sau đó đặt bảng đối chiếu song song hệ số và sai số giữa OLS và mô hình dự phòng (Huber/RANSAC hoặc Ridge) để lập luận minh bạch.

---

## 4. Cơ chế phục hồi lỗi & bảo vệ tệp (`resilience.py`)

### 4.1 Thử lại lùi theo hàm mũ (`retry_with_backoff` & `run_with_retry`)
- Hỗ trợ cả dạng decorator (`@retry_with_backoff(...)`) lẫn lời gọi trực tiếp (`run_with_retry(fn, ...)`).
- Thời gian chờ tăng theo công thức $d_k = \min(d_{\max}, d_0 \cdot 2^{k-1})$ nhân nhiễu ngẫu nhiên `1 ± jitter` nhằm tránh nghẽn đồng thời khi gọi tài nguyên ngoài.
- Tự động ghi nhận telemetry (`attempts`, `succeeded`, `elapsed_seconds`, `delays`, `errors`) vào thuộc tính `func.last_telemetry` hoặc trả kèm khi đặt `return_telemetry=True`.

### 4.2 Thao tác nguyên tử trên tệp Word (`atomic_docx_operation`)
```python
from resilience import atomic_docx_operation

op = atomic_docx_operation("bao_cao.docx", fallback_suffix="_Updated")
with op as work_path:
    doc.save(work_path)
print("Tệp đã lưu cuối cùng:", op.final_path)
```
- **Chụp bản sao an toàn trước khi sửa**: nếu khối `with` ném ngoại lệ giữa chừng, tệp gốc được khôi phục nguyên vẹn (`op.rolled_back == True`) và tệp tạm được dọn sạch.
- **Chống sập khi tệp đang mở (`PermissionError`)**: nếu bước ghi thay thế `os.replace` bị từ chối vì tệp `.docx` đang bị khóa bởi Microsoft Word, context manager tự chuyển sang lưu tại `<stem>_Updated.docx` (`op.fallback_used == True`) và cập nhật `op.final_path` thay vì dừng đột ngột.

### 4.3 Bảo vệ lời gọi Word COM (`safe_word_com_call`)
- Tự động khởi tạo/giải phóng COM trong luồng làm việc (`pythoncom.CoInitialize` / `CoUninitialize`) với giới hạn thời gian `timeout_seconds` (mặc định 120 giây), tránh treo tiến trình vô hạn nếu Word bật hộp thoại ẩn.
- Bắt riêng mã lỗi COM tạm thời `RPC_E_CALL_REJECTED` (`-2147418111`) và `RPC_E_SERVERCALL_RETRYLATER` (`-2147417846`) để thử lại tối đa `max_attempts` lần.
- Chủ động dọn các tệp khóa rác `~$*` trong `cleanup_dir` trước khi thử lại và sau khi kết thúc.

---

## 5. Quy trình kiểm chứng chéo (`CrossVerifier`)

`CrossVerifier` cung cấp 4 phép kiểm tra độc lập (có thể gọi trực tiếp qua lớp `CrossVerifier.verify_*` hoặc qua thực thể):

1. **`CrossVerifier.verify_linear_system(A, b, x, tol=1e-8)`**:
   - Kiểm tra chuẩn vô cùng sai số dư $\|Ax - b\|_\infty \le \text{tol}$.
   - Kiểm tra điều kiện có nghiệm theo định lý Rouché-Capelli ($\operatorname{rank}(A) = \operatorname{rank}([A \mid b])$) và tính duy nhất của nghiệm ($\operatorname{rank}(A) = n$).
2. **`CrossVerifier.verify_regression_fit(result, tol=1e-6)`**:
   - **Lớp 1 (Trực giao)**: xác minh điều kiện cực trị phương trình chuẩn $\|X^T (X\hat{\beta} - y)\|_\infty \le \text{tol}$.
   - **Lớp 2 (LOOCV độc lập)**: tự khớp lại hồi quy OLS rời từng điểm $n$ lần độc lập và đối chiếu sai số từng quan sát với công thức đóng ma trận Hat $e_i / (1 - h_{ii})$, yêu cầu sai lệch $< 10^{-8}$.
   - **Lớp 3 (ANOVA)**: kiểm tra đồng nhất thức phân rã tổng bình phương $\text{SST} = \text{SSR} + \text{SSE}$.
3. **`CrossVerifier.verify_matrix_decomposition(A, P, D, tol=1e-8)`**:
   - Xác minh $\|PD - AP\|_\infty \le \text{tol}$, kiểm tra tính khả nghịch $|\det(P)| > \text{tol}$ và kiểm tra tính đường chéo của $D$.
4. **`CrossVerifier.verify_docx_vs_pdf(docx_path, pdf_path)`**:
   - Đọc cấu trúc gốc từ `.docx` qua `python-docx` và đối chiếu với `.pdf` đã xuất qua PyMuPDF (`fitz`):
     - Số trang PDF $> 0$.
     - Mọi tiêu đề `Heading 1` trong DOCX đều xuất hiện trong nội dung PDF.
     - Số lượng `Caption` có trường động `SEQ` trong DOCX khớp với số `Caption` hiển thị trong PDF (đã lọc các dòng mục lục có dấu chấm dẫn).
     - Khớp siêu dữ liệu `/Author` giữa DOCX và PDF.
     - Không tồn tại chuỗi lỗi trường/placeholder (`DEFAULT_BAD_TOKENS`) và không có font CJK fallback (`YuGothic`, `MS Gothic`, `MS Mincho`, ...).

---

## 6. Quy trình mẫu khép kín

```python
from regression_engine import (
    compare_regression_models,
    fit_regression,
    plot_regression_diagnostics,
)
from resilience import CrossVerifier, atomic_docx_operation

x = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]
y = [2.1, 4.0, 5.9, 8.2, 10.1, 12.0, 14.2, 15.8, 18.1, 20.0]

res = fit_regression(x, y, degree=1)
check = CrossVerifier.verify_regression_fit(res)
assert check["passed"], check["errors"]

cmp_info = compare_regression_models(x, y, degrees=(1, 2, 3))
pred = res.predict(15.0)  # Phát hiện is_extrapolation == True
plot_regression_diagnostics(res, "regression_diag.png", dpi=300)
```
