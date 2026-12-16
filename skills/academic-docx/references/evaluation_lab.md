# Phòng thí nghiệm Kiểm định Đa tầng & Giả lập Đa lần thử (Evaluation Lab)

Tài liệu này mô tả kiến trúc kiểm định định lượng của **Thesis** nhằm đánh giá độ chính xác, tính ổn định giữa nhiều lần thử giả lập người dùng thực tế và khả năng chống chịu số học của động cơ hồi quy thống kê.

---

## 1. Kiến trúc 5 bước kiểm định tường minh

Mỗi lần thử (`trial`) của từng kịch bản đều đi qua đúng 5 bước có đo thời gian thực thi (`ms`), trạng thái đạt/không đạt (`passed`) và ghi chú chẩn đoán chi tiết:

1. **`discovery_and_intake` (Khám phá & Đánh giá đầu vào)**
   - Tự động quét tài liệu mẫu cục bộ (khi truyền `--scan-dir`, tối đa 2 cấp thư mục) bằng `lstat()` bỏ qua NTFS `ReparsePoint`, symlink và tệp OneDrive chỉ lưu trên đám mây.
   - Chặn tuyệt đối các tệp giấy tờ cá nhân/tài chính theo bộ lọc từ khóa tên tệp (`cccd`, `cmnd`, `bhyt`, `giaykhaisinh`, `hocba`, `hoadon`, `invoice`, `thumoinhaphoc`, `phieuthongtin`, `phieuxacnhan`, `so_yeu_ly_lich`, `chungnhan`, `enrollment`, `san luong`...) và ẩn danh toàn bộ tên hiển thị thành `discovered_sample_01<ext>` cùng che đường dẫn/email/mã định danh.
   - Chạy `intake_confidence.analyze_intake` để chấm điểm nhận diện thể loại Bayesian, kiểm toán tổng điểm rubric, gắn cờ trang sơ đồ cần soi PNG và chọn lọc bằng chứng MMR đúng ngân sách từ.
2. **`computation_and_regression` (Tính toán, Hồi quy & OMML)**
   - Chạy `regression_engine.fit_regression` trên dữ liệu số của lần thử, kiểm chứng chéo độc lập bằng `CrossVerifier` (phương trình chuẩn trực giao, đối chiếu LOOCV công thức đóng vs fit rời $n$ lần, đồng nhất thức ANOVA $SST = SSR + SSE$, hệ tuyến tính và chéo hóa ma trận).
   - Biên dịch công thức LaTeX sang Word Equation OMML và kiểm tra cấu trúc ECMA-376 bằng `latex_omml.validate_omml_tree`.
   - Kiểm tra độ chính xác hình học 2D/3D (`geometry_plots`) và xác minh mã ISBN/DOI/lược đồ nguồn học thuật qua `source_catalog.verify_citation_entry`.
3. **`document_synthesis` (Tổng hợp tài liệu DOCX thực tế)**
   - Dựng tệp `.docx` hoàn chỉnh bằng `templates_gallery` / `docx_helpers` kết hợp `source_catalog`, `latex_omml` và làm sạch gói XML bằng `sanitize_docx_package`.
   - Phản ánh đúng biến thể của lần thử (đổi chuẩn trích dẫn APA 7/IEEE, bổ sung công thức OMML, cập nhật số liệu sau nhiễu/làm sạch `NaN`, thay đổi nhịp văn xuôi).
4. **`preflight_and_rubric_grading` (Kiểm định 12 cổng & Chấm 6 trục)**
   - Chạy `check_docx.check_docx` với đủ 12 nhóm kiểm tra (kèm `--genre` ứng với luật trong `mandatory_rules.toml`).
   - Đo hệ số biến thiên độ dài câu (Sentence-Length Burstiness CV) và kiểm tra vệ sinh gói ZIP (`customXml`, `ZOTERO_PREF`, `core.xml`, trung tính trường/khoa `UNI=0`, không lộ `PII=0`).
   - Khi bật `--with-pdf`, xuất PDF qua Word COM (`export_pdf.py`) và đối chiếu chéo `CrossVerifier.verify_docx_vs_pdf` trên lần thử đại diện.
5. **`cross_trial_stability` (Ổn định đa lần thử & Baseline)**
   - Tổng hợp qua $K$ lần thử bằng `numpy`: điểm trung bình $\mu$, độ lệch chuẩn $\sigma$, hệ số biến thiên `CV%`, `Min/Max`, khoảng tin cậy `95% Bootstrap CI`, `Pass@1`, `Pass@k`, tỷ lệ nhất quán toàn bộ $K$ lần thử và tỷ lệ sạch 12 cổng `check_docx`.
   - So sánh tự động với tệp baseline (nếu có) để gắn nhãn `[REGRESSED]`, `[IMPROVED]` hoặc `[STABLE]`.

---

## 2. Thang chấm định lượng 6 trục (Tổng 100 điểm)

| Trục chấm điểm | Trọng số tối đa | Tiêu chí định lượng cốt lõi |
| --- | ---: | --- |
| `intake_precision` | 15 | Khớp thể loại kỳ vọng, hiệu chuẩn điểm tin cậy, kiểm toán rubric, lọc bằng chứng MMR và nhận diện ngôn ngữ. |
| `math_regression_integrity` | 25 | Hồi quy OLS + `CrossVerifier` 3 lớp, biên dịch & xác thực cây OMML, độ chính xác hình học 2D/3D và tính hữu hạn JSON. |
| `structural_compliance` | 20 | 0 lỗi phân cấp Heading, Caption trường động & đúng vị trí, `<w:tblHeader/>`, không đoạn trống liên tiếp, không mồ côi và đạt cổng thể loại. |
| `citation_and_verifiability` | 15 | Song ánh 1-1 trích dẫn thân bài với Tài liệu tham khảo, vượt qua `verify_citation_entry` (ISBN/DOI) và bảo vệ cổng `InformationGate`. |
| `prose_naturalness_de_ai` | 15 | 0 sáo ngữ AI, 0 dấu gạch ngang dài trong văn xuôi, 0 placeholder sót và nhịp độ độ dài câu tự nhiên (`burstiness_cv >= 0.25`). |
| `forensic_and_pdf_hygiene` | 10 | Đủ 4 nhóm font `rFonts` (`w:eastAsia`), 0 font CJK fallback, không sót `customXml`/`ZOTERO_PREF`, sạch `core.xml`, `UNI=0`, `PII=0` và kiểm tra PDF tùy chọn. |

Ngưỡng đạt của một lần thử (`passed=True`): tổng điểm **$\ge 80.0 / 100$** đồng thời đạt **0 lỗi trên toàn bộ 12 cổng `check_docx`**.

---

## 3. Bộ 8 chế độ kiểm thử áp lực hồi quy thống kê

`run_regression_stress_suite()` luôn kiểm tra đủ 8 tình huống biên số học và xuất JSON hữu hạn (`allow_nan=False`):

| Mã chế độ | Bản chất dữ liệu | Kỳ vọng kiểm định |
| --- | --- | --- |
| `R1_clean_linear` | Tuyến tính chuẩn nhiễu Gauss nhẹ ($n=20$) | $R^2$ cao, khớp LOOCV Hat-matrix vs brute-force, `expected_fallbacks=[]`. |
| `R2_quadratic_curvature` | Phi tuyến bậc 2 đối xứng ($n=21$) | `compare_regression_models` chọn đúng bậc 2 theo cả BIC và LOOCV. |
| `R3_anscombe_outlier` | Bộ Anscombe III chứa điểm ngoại lai Cook's D cao | Phát hiện Cook's D vượt $4/n$ và kích hoạt `huber` hoặc `ransac`. |
| `R4_extreme_leverage` | Đòn bẩy cực đoan `x=[0,0,0,0,100], y=[1,1.1,0.9,1,500]` | Chống hiện tượng che khuất phần dư (leverage masking), kích hoạt dự phòng bền vững. |
| `R5_severe_multicollinearity` | Đa biến 2 cột gần phụ thuộc tuyến tính ($n=24$) | Phát hiện `max_vif > 50` và tự động kích hoạt `ridge`. |
| `R6_noiseless_collinear_scale` | Tuyến tính sạch không nhiễu ở thang đo $10^7$ | Khớp chính xác tuyệt đối, KHÔNG kích hoạt giả `huber`/`ransac`. |
| `R7_missing_nan_dirty` | Dữ liệu thực tế lẫn `NaN` chạy với `nan_policy="omit"` | Tự loại bỏ dòng khuyết không crash ($n=10$) và ghi cảnh báo rõ ràng. |
| `R8_small_sample_saturated` | Mẫu bão hòa bậc tự do ($n=3$, bậc 2, $df_{\text{resid}}=0$) | Đặt `loocv_rmse=None`, xuất JSON `allow_nan=False` an toàn và ghi cảnh báo. |

---

## 4. Cơ chế giả lập người dùng đa lần thử & Phát hiện thoái lui

Với mỗi kịch bản (7 kịch bản chuẩn: `network_exam`, `lab_report`, `data_regression_report`, `research_imrad`, `essay_political_social`, `software_project`, `math_stem_solutions` cùng các mẫu tự khám phá nếu có), `generate_trial_perturbations()` tạo $K$ lần thử tái lập theo `--seed`:

- **Trial 0 (`baseline`)**: yêu cầu chuẩn mực gốc.
- **Trial 1 (`colloquial_compact`)**: lời nhắc khẩu ngữ ngắn gọn tiếng Việt kèm biến thiên khoảng trắng.
- **Trial 2 (`strict_rubric_reorder`)**: yêu cầu khắt khe theo rubric kèm đảo thứ tự mục trong đề bài.
- **Trial 3 (`numeric_jitter_nan`)**: nhiễu số liệu đo đạc nhỏ và chèn 1 điểm `NaN` kiểm tra cơ chế `nan_policy="omit"`.
- **Trial 4 (`citation_style_switch`)**: chuyển đổi chuẩn trích dẫn `APA 7` $\leftrightarrow$ `IEEE` (khi thể loại cho phép) và đối chiếu song ánh.
- **Trial 5+ (`latex_enrichment`)**: bổ sung biểu thức LaTeX chuyên sâu (tích phân, ma trận, tổng) kiểm chứng cây OMML.

Khi truyền `--baseline <duong_dan_summary.json>`, `compare_with_baseline()` gắn cờ:
- **`[REGRESSED]`**: điểm trung bình giảm $> 1.5$, hoặc `Pass@k` giảm $> 5\%$, hoặc một kịch bản giảm $> 3.0$ điểm, hoặc có chế độ hồi quy tụt từ PASS sang FAIL.
- **`[IMPROVED]`**: không có thoái lui và có cải thiện vượt ngưỡng ở điểm trung bình, `Pass@k` hoặc số chế độ hồi quy đạt chuẩn.
- **`[STABLE]`**: biến động nằm trong dải an toàn.

---

## 5. Lệnh chạy CLI và Giao diện Workbench

### Chạy bộ kiểm định dòng lệnh (PowerShell 5.1)

```powershell
# Chạy nhanh 7 kịch bản chuẩn + 8 chế độ stress hồi quy (5 lần thử mỗi kịch bản)
python scripts/eval_lab/cli.py --only-builtin --trials 5 --out-dir ./output/eval_runs/latest

# Quét thêm tài liệu mẫu cục bộ (tự lọc PII và giấy tờ cá nhân) và lưu baseline
python scripts/eval_lab/cli.py --scan-dir ./samples --trials 5 --out-dir ./output/eval_runs/run_01 --save-baseline ./output/eval_runs/baseline.json

# Chạy lại và đối chiếu phát hiện thoái lui so với baseline
python scripts/eval_lab/cli.py --only-builtin --trials 5 --baseline ./output/eval_runs/baseline.json --out-dir ./output/eval_runs/latest
```

Các tệp đầu ra trong `--out-dir`:
- `summary.json`: toàn bộ số liệu định lượng, 5 bước, 6 trục, đa lần thử và dữ liệu đường cong 8 chế độ hồi quy (tuân thủ `allow_nan=False`).
- `BENCHMARK_REPORT.md`: báo cáo tóm tắt tiếng Việt kèm bảng đối chiếu chi tiết.
- `charts/stage_waterfall_and_axes.png`, `charts/trial_stability_boxplot.png`, `charts/regression_regimes_grid.png`: 3 biểu đồ PNG 300 DPI chuẩn STIX.
- `dashboard.html`: bảng điều khiển tự chứa mở trực tiếp bằng trình duyệt mà không cần máy chủ (tự sinh khi có `eval_lab/server.py`).

### Mở giao diện tương tác Workbench (nội bộ, ngoại tuyến 100%)

```powershell
python scripts/eval_lab/server.py --host 127.0.0.1 --port 8788 --run-dir ./output/eval_runs/latest
```
