# Báo cáo Phân tích Dữ liệu, Thống kê & Hồi quy (`data_regression_report`)

## 1. Khi nào dùng
- Áp dụng cho **báo cáo phân tích dữ liệu thống kê**, **bài tập lớn Kinh tế lượng (Econometrics)**, **báo cáo Xác suất thống kê ứng dụng**, **mô hình hóa hồi quy tuyến tính đơn biến / đa biến / đa thức / Ridge**, hoặc bài phân tích định lượng có kiểm định giả thuyết và chẩn đoán phần dư.
- Đặc trưng: mọi con số ước lượng, trị số `p`, khoảng tin cậy `95% CI`, chỉ số `R²`, `Adj. R²`, `RMSE`, `AIC`/`BIC` và biểu đồ chẩn đoán đều phải được **tính toán trực tiếp từ dữ liệu thật bằng mã nguồn kiểm chứng được** (như [../../scripts/regression_engine.py](../../scripts/regression_engine.py)) và báo cáo theo chuẩn **APA 7 JARS-Quant**.

## 2. Profile định dạng khuyến nghị
- **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)) cho báo cáo dự án môn học hoặc bài tập lớn định lượng:
  - Khổ A4, `Times New Roman 13 pt`, căn đều 2 biên (`Justify`), thụt đầu dòng `1.27 cm`, giãn dòng `1.3 lines`, lề `T=3.0, B=3.0, L=3.5, R=2.0 cm` (ưu tiên template của khoa/trường nếu có).
  - Công thức mô hình hồi quy và kiểm định dựng bằng **OMML (`Cambria Math`)** chuẩn **ISO 80000-2** (dấu trừ `−` `U+2212`, hàm/toán tử đứng thẳng).
  - Bảng thống kê mô tả, bảng hệ số hồi quy và bảng so sánh mô hình có tiêu đề bảng đặt **phía trên** (`Bảng X.Y: ...`), lặp tiêu đề `<w:tblHeader/>`, căn phải cột số với độ chính xác chữ số thập phân thống nhất.
  - Biểu đồ hồi quy kèm dải tin cậy `95% CI` / dải dự báo `95% PI` và biểu đồ chẩn đoán phần dư (`Residuals vs. Fitted`, `Q-Q Plot`) xuất ảnh độ phân giải cao (`200-300 DPI`) với chú thích `Hình X.Y` đặt **phía dưới**.

## 3. Cấu trúc chương mục chuẩn
1. **Trang bìa** (hoặc khối tiêu đề gọn cho báo cáo ngắn), **Tóm tắt kết quả định lượng** (nếu bài dài > 10 trang) và **Mục lục**.
2. **PHẦN 1 / CHƯƠNG 1. ĐẶT VẤN ĐỀ VÀ MỤC TIÊU PHÂN TÍCH**:
   - Câu hỏi phân tích và ý nghĩa thực tiễn của mối quan hệ giữa biến phụ thuộc ($Y$) và các biến giải thích ($X_1, X_2, \dots, X_p$).
   - Phát biểu tường minh cặp giả thuyết nghiên cứu ($H_0$ và $H_1$) kèm mức ý nghĩa $\alpha$ chọn trước (thường $\alpha = 0.05$).
3. **PHẦN 2 / CHƯƠNG 2. MÔ TẢ DỮ LIỆU VÀ PHƯƠNG PHÁP MÔ HÌNH HÓA**:
   - Nguồn gốc dữ liệu, cỡ mẫu $n$, định nghĩa từng biến và đơn vị đo.
   - Quy trình làm sạch dữ liệu: xử lý giá trị thiếu, giá trị ngoại lai (nêu rõ quy tắc loại trừ nếu có, không xóa điểm dữ liệu tùy tiện).
   - **Bảng thống kê mô tả (Descriptive Statistics)**: `Biến`, `Đơn vị`, `n`, `Trung bình (M)`, `Độ lệch chuẩn (SD)`, `Min`, `Trung vị (Median)`, `Max`.
   - Biểu diễn phương trình mô hình hồi quy lý thuyết (OMML) và tiêu chí lựa chọn/đánh giá mô hình (`R²`, `Adj. R²`, `RMSE`, `MAE`, `AIC`, `BIC`, kiểm định chéo k-fold nếu so sánh dự báo).
4. **PHẦN 3 / CHƯƠNG 3. KẾT QUẢ ƯỚC LƯỢNG, CHẨN ĐOÁN VÀ SO SÁNH MÔ HÌNH**:
   - **Đánh giá độ phù hợp tổng thể**: báo cáo đủ `F(df1, df2)`, `p`, `R²`, `Adj. R²`, `RMSE`.
   - **Bảng hệ số ước lượng chuẩn APA 7**: `Biến`, `Hệ số (Beta)`, `Sai số chuẩn (SE)`, `Thống kê t`, `Trị số p`, `Khoảng tin cậy 95% CI`, `VIF` (cho hồi quy đa biến).
   - **Diễn giải kinh tế / vật lý của hệ số**: nêu rõ mức thay đổi kỳ vọng của $Y$ khi $X_j$ tăng 1 đơn vị trong điều kiện giữ nguyên các biến còn lại (*ceteris paribus*).
   - **Chẩn đoán giả định hồi quy (Regression Diagnostics)**:
     - Biểu đồ `Residuals vs. Fitted` và `Normal Q-Q Plot`.
     - Kết quả kiểm định chuẩn phần dư (**Shapiro-Wilk**), phương sai đồng nhất (**Breusch-Pagan**), tự tương quan (**Durbin-Watson**), đa cộng tuyến (**VIF**) và điểm ảnh hưởng (**Cook's Distance**).
     - Biện pháp khắc phục khi giả định bị vi phạm (biến đổi log, thêm số hạng bậc hai, dùng sai số chuẩn vững HC3 hoặc hồi quy Ridge).
   - **Bảng so sánh các mô hình ứng viên**: đối chiếu mô hình tuyến tính, đa thức, log-tuyến tính hoặc có điều chuẩn trên cùng tập dữ liệu.
5. **PHẦN 4 / CHƯƠNG 4. THẢO LUẬN, GIỚI HẠN VÀ KẾT LUẬN**:
   - Trả lời thẳng câu hỏi phân tích và kết luận bác bỏ hay chưa đủ cơ sở bác bỏ $H_0$.
   - Phân biệt rạch ròi **tương quan (correlation)** với **quan hệ nhân quả (causation)**; cảnh báo rủi ro **ngoại suy (extrapolation)** ra ngoài miền giá trị quan sát.
   - Nêu rõ hạn chế của bộ dữ liệu (biến bị bỏ sót, cỡ mẫu, sai số đo lường) và khuyến nghị ứng dụng thực tế.
6. **TÀI LIỆU THAM KHẢO** (chuẩn APA 7 hoặc IEEE, trích đúng sách giáo khoa thống kê/hồi quy và nguồn công bố dữ liệu).

## 4. Độ dài gợi ý
- Báo cáo thực hành phân tích dữ liệu / hồi quy một bộ dữ liệu: **8-15 trang**.
- Tiểu luận / đồ án Kinh tế lượng hoặc Khoa học dữ liệu hoàn chỉnh: **18-30 trang**.

## 5. Tiêu chí Rubric thường gặp
- **Tiền xử lý và khám phá dữ liệu minh bạch (EDA)** (15-20%): Đủ bảng thống kê mô tả, biểu đồ phân tán/tương quan, mô tả rõ đơn vị đo.
- **Độ chính xác tính toán và chuẩn báo cáo APA 7 JARS** (30%): Khớp 100% giữa số liệu trong bảng, công thức, biểu đồ và văn bản diễn giải; báo cáo đủ `F`, `t`, `p`, `95% CI`, `R²`, `Adj. R²`, `RMSE`.
- **Chẩn đoán giả định hồi quy đầy đủ** (25%): Không dừng lại ở chạy OLS rồi nhận kết quả ngay; có kiểm định chuẩn, phương sai đồng nhất, đa cộng tuyến, ngoại lai và hướng xử lý.
- **Diễn giải chuyên môn và trung thực về giới hạn** (15-20%): Giải thích đúng ý nghĩa hệ số, không suy diễn nhân quả quá mức, có cảnh báo ngoại suy.
- **Hình thức trình bày bảng biểu, đồ thị và trích dẫn** (10%): Đồ thị sắc nét, có chú thích đơn vị trục, bảng căn thập phân thẳng cột.

## 6. Các bẫy dễ mất điểm
- **Chỉ báo cáo `R²` cao mà bỏ qua kiểm định phần dư**: Một mô hình phi tuyến hoặc có điểm đòn bẩy mạnh vẫn có thể cho `R² > 0.90` dù vi phạm nghiêm trọng giả định tuyến tính và phương sai không đổi.
- **Nhầm lẫn ý nghĩa trị số `p`**: Viết sai kiểu *"p = 0.02 chứng tỏ xác suất giả thuyết H0 đúng là 2%"* hoặc ghi `p = 0.000` thay vì `p < .001`.
- **Đánh đồng tương quan với nhân quả**: Dữ liệu quan sát cắt ngang không đủ để khẳng định biến $X$ trực tiếp gây ra $Y$ nếu chưa kiểm soát biến nhiễu hoặc thiết kế thí nghiệm ngẫu nhiên.
- **Dùng mô hình ngoại suy quá xa miền dữ liệu mà không cảnh báo**: Dự báo tại các điểm nằm ngoài đoạn $[\min(X), \max(X)]$ dễ cho sai số lớn hoặc giá trị vô nghĩa về mặt thực tế (như sản lượng âm).
- **Lệch số liệu giữa bảng hệ số, phương trình và biểu đồ**: Phải sinh bảng, công thức và đồ thị từ cùng một lần chạy `regression_engine.py` để đảm bảo nhất quán tuyệt đối.

## 7. Nguồn tham khảo & tiêu chuẩn đã xác minh
- Montgomery, D. C., Peck, E. A., & Vining, G. G. (2021). *Introduction to Linear Regression Analysis* (6th ed.). John Wiley & Sons. (ISBN `978-1-119-57872-7`).
- Kutner, M. H., Nachtsheim, C. J., Neter, J., & Li, W. (2005). *Applied Linear Statistical Models* (5th ed.). McGraw-Hill/Irwin. (ISBN `978-0-07-310874-2`).
- Wooldridge, J. M. (2020). *Introductory Econometrics: A Modern Approach* (7th ed.). Cengage Learning. (ISBN `978-1-337-55886-0`).
- James, G., Witten, D., Hastie, T., & Tibshirani, R. (2021). *An Introduction to Statistical Learning: with Applications in R* (2nd ed.). Springer. (ISBN `978-1-0716-1417-4`).
- Đào Hữu Hồ. (2010). *Xác suất thống kê*. NXB Đại học Quốc gia Hà Nội.

## 8. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu đặt bài toán hồi quy**:
  > *"Biến động chi phí vận hành theo sản lượng đầu ra là cơ sở trực tiếp để bộ phận kế hoạch lập dự toán theo quý. Báo cáo này sử dụng dữ liệu 120 đợt sản xuất nhằm ước lượng mô hình hồi quy đa biến giữa tổng chi phí vận hành với sản lượng, số giờ chạy máy và tỷ lệ phế phẩm, đồng thời kiểm định các giả định cổ điển của phương pháp bình phương tối thiểu thông thường."*
- **Diễn giải kết quả mô hình theo chuẩn APA 7**:
  > *"Mô hình hồi quy đa biến có ý nghĩa thống kê chung ở mức 1%, F(3, 116) = 84.62, p < .001, giải thích được 68.6% phương sai của chi phí vận hành (R² = 0.686, Adj. R² = 0.678, RMSE = 4.18 triệu đồng). Như trình bày tại Bảng 3.2, khi giữ nguyên hai biến còn lại, mỗi đơn vị sản lượng tăng thêm gắn với mức tăng trung bình 0.42 triệu đồng chi phí, t(116) = 11.35, p < .001, 95% CI [0.35, 0.49]."*
- **Kết luận kèm chẩn đoán và giới hạn**:
  > *"Các kiểm định Shapiro-Wilk (p = .312) và Breusch-Pagan (p = .184) chưa ghi nhận dấu hiệu vi phạm giả định phân phối chuẩn hay phương sai đồng nhất của phần dư, trong khi mọi giá trị VIF đều dưới 2.1. Tuy nhiên, dữ liệu hiện mới thu thập trong giai đoạn công suất máy từ 60% đến 90%, vì vậy không nên dùng phương trình ước lượng này để dự báo chi phí ở mức công suất quá tải trên 95%."*
