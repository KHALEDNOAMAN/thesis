# Bài giải Toán & Báo cáo bài tập STEM (`math_stem_solutions`)

## 1. Khi nào dùng
- Dùng cho báo cáo giữa kỳ, báo cáo cuối kỳ hoặc bài tập lớn các môn Toán và Khoa học kỹ thuật: **Đại số tuyến tính**, **Giải tích**, **Toán rời rạc**, **Xác suất thống kê**, **Phương pháp tính**, **Vật lý đại cương**, **Mạch điện**.
- Đặc trưng: mỗi bước biến đổi phải chính xác tuyệt đối, công thức dựng bằng **Word Equation OMML (`Cambria Math`)** và trích dẫn rõ định lý/định luật/thuật toán làm cơ sở.

## 2. Profile định dạng khuyến nghị
- **Báo cáo giữa kỳ / cuối kỳ nộp theo mẫu của khoa/trường**: Dùng **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)). Giữ nguyên đánh số chương mà đề bài quy định (ví dụ đề ghi `Chapter 1: Solutions` thì giữ `CHƯƠNG 1. LỜI GIẢI`).
- **Bài tập tuần / bài nộp cá nhân không bắt buộc khung bìa Khoa**: Dùng **Profile B** ([../profile_compact_answer.md](../profile_compact_answer.md)) với dòng đầu ghi họ tên và MSSV, công thức OMML `Cambria Math 12 pt`.

## 3. Cấu trúc chương mục chuẩn
- **Với Profile A**:
  1. Bìa ngoài, Bìa lót (`ThS.` tiếng Việt / `MIT.` tiếng Anh), Lời cảm ơn, Lời cam đoan (chữ ký gọn trang `ii`), Tóm tắt (thẳng lề), Mục lục, Danh mục hình vẽ, Danh mục bảng biểu, Danh mục chữ viết tắt.
  2. `CHƯƠNG 1. LỜI GIẢI` (hoặc nhiều chương nếu đề tách chương lý thuyết và chương bài tập):
     - `1.1 Bài 1` → `1.k Bài k`: Tóm tắt ngắn đề bài → từng bước biến đổi có trích dẫn kiến thức nền lồng tự nhiên bằng chữ in đậm → kiểm tra/thử lại kết quả → câu kết luận gọn (`add_plain_conclusion`).
  3. `TÀI LIỆU THAM KHẢO` (APA 7, chỉ dùng giáo trình thật đã xác minh).
- **Với Profile B**:
  1. Dòng thông tin sinh viên (`Họ và tên` + `MSSV`).
  2. Các mục `Bài 1`, `Bài 2`, ... chia rõ câu `a)`, `b)`, `c)`, công thức OMML căn giữa, bảng số liệu viền đen `0.5 pt`.

## 4. Độ dài gợi ý
- Bài tập tuần (2–4 bài): **3–8 trang**.
- Báo cáo cuối kỳ 8–10 bài đầy đủ chứng minh, ma trận và bảng biểu: **18–30 trang** (ví dụ báo cáo ĐSTT `SV000002_SV000001_VN.pdf` gồm 27 trang cả phần đầu).

## 5. Tiêu chí Rubric thường gặp
Xem chi tiết bảng ánh xạ và từng mốc điểm trong [../rubric_checklist.md](../rubric_checklist.md). Tóm lược 4 trụ cột:
1. **Kiến thức nền (Background knowledge)**: Nêu tường minh tên định lý, định luật, quy tắc, thuật toán ở mỗi bước tính (thiếu dễ mất `0.25` điểm/bài).
2. **Đầy đủ các bước biến đổi trung gian**: Không chỉ ghi đáp số cuối (`final answer only` bị chặn điểm rất thấp).
3. **Chính xác toán học**: Kiểm chứng 100% bằng Python (`numpy` + `fractions`; máy không cài `sympy`).
4. **Đáp ứng đủ mọi ý phụ & điều kiện biên**: Giải thích loại nghiệm âm, điều kiện `f_i >= 0`, kết luận tính khả nghịch, phân tích ngoại suy.

## 6. Các bẫy dễ mất điểm
Tổng hợp từ [../rubric_checklist.md](../rubric_checklist.md) và [../pitfalls.md](../pitfalls.md):
- **Gram-Schmidt**: Dù bộ vector đầu vào đã trực giao sẵn, vẫn phải viết tường minh mọi tích vô hướng (`= 0`) và hình chiếu bằng vector không; bỏ bước sẽ bị chặn trần `0.5/1.0`.
- **Ma trận chuyển cơ sở**: Phát biểu rõ quy ước định nghĩa ở câu `(a)` và nhất quán ở câu `(b)`; không gán quy ước vào tên sách khi chưa kiểm chứng.
- **Chứng minh cơ sở trong `R^n`**: Tính `det(A) != 0` mới chứng minh được độc lập tuyến tính; bắt buộc dẫn thêm **Định lý số chiều của cơ sở** (`dim(R^n) = n`) để kết luận là cơ sở.
- **Chéo hóa ma trận**: Luôn ghi đủ cả `P` và `D` đúng thứ tự cột trị riêng + giải thích vì sao `P` khả nghịch.
- **Bình phương tối thiểu**: Loại nghiệm âm có giải thích + so sánh định lượng (`SSE`/`R^2`) + bình luận rủi ro ngoại suy.
- **Mạch điện Kirchhoff**: Xem hình đề bài bằng PNG để chốt cực `(+)/(-)` của từng nguồn, nêu rõ quy ước dấu nguồn, giải hệ bằng khử Gauss.
- **Lỗi kỹ thuật OMML**: Dùng ngoặc 2 lớp `m_delim([[a, b]], "[", "]")` để tránh chèn dấu `|`, không tạo `<m:sSup>` với cơ số rỗng, không dùng ký tự Unicode trần (`⇒`, `∈`, `≠`) ngoài OMML.

## 7. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Lồng kiến thức nền tự nhiên (không dùng nhãn khuôn mẫu AI)**:
  > *"Áp dụng **thuật toán khử Gauss** lên ma trận mở rộng `[A | b]`, ta thực hiện các phép biến đổi sơ cấp theo dòng để đưa hệ phương trình về dạng bậc thang."*
- **Dẫn định lý kết luận cơ sở**:
  > *"Vì định thức của ma trận tạo bởi ba vector khác 0 nên tập `S` độc lập tuyến tính. Theo **Định lý số chiều của cơ sở**, trong không gian `R^3` có số chiều bằng 3, mọi tập gồm đúng ba vector độc lập tuyến tính đều tạo thành một cơ sở của `R^3`."*
- **Kết luận bình phương tối thiểu tự nhiên**:
  > *"Mô hình bậc hai cho tổng bình phương sai số `SSE` nhỏ hơn đáng kể so với mô hình tuyến tính trên năm tháng quan sát. Tuy nhiên, việc dùng mô hình ngoại suy tới ngưỡng 20 độ nằm rất xa miền dữ liệu đo thực tế nên kết quả dự đoán chỉ mang tính tham khảo ngắn hạn."*
