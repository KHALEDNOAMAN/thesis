# Báo cáo nghiên cứu khoa học / NCKH sinh viên (`research_report`)

## 1. Khi nào dùng
- Dùng cho **đề tài Nghiên cứu khoa học sinh viên (NCKH)**, **bài báo hội nghị/tạp chí sinh viên**, **bài tập nghiên cứu chuyên sâu** có câu hỏi nghiên cứu, tổng quan tài liệu (Literature Review / Related Work), đề xuất phương pháp và đánh giá thực nghiệm định lượng.
- Khác với đồ án phần mềm (trọng tâm vào chức năng sản phẩm), báo cáo NCKH đặt trọng tâm vào **tính mới của phương pháp**, **thiết kế thực nghiệm tái lập được** và **đối chứng định lượng với các phương pháp nền (baseline)**.

## 2. Profile định dạng khuyến nghị
- **Báo cáo tổng kết đề tài NCKH nộp theo mẫu đơn vị đào tạo**: Dùng **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)) — khổ A4, `Times New Roman 13 pt`, đủ phần đầu La Mã (có Tóm tắt tiếng Việt và `Abstract` tiếng Anh), đánh số hình/bảng động, tài liệu tham khảo chuẩn **IEEE** (cho khối kỹ thuật/CNTT) hoặc **APA 7** (cho Khoa học xã hội/Kinh tế).
- **Bài báo nộp hội nghị theo mẫu IEEE 2 cột**: Cần đối chiếu trực tiếp template `.docx` của hội nghị/khoa (không tự phỏng đoán kích thước cột nếu có file mẫu).

## 3. Cấu trúc chương mục chuẩn (Khung IMRaD mở rộng)
1. **Trang bìa, Lời cảm ơn, Lời cam đoan** (theo mẫu NCKH của Khoa/Trường).
2. **Tóm tắt (Tiếng Việt) & Abstract (Tiếng Anh)** (~150–250 từ mỗi bản) kèm **Từ khóa / Keywords** (3–5 từ khóa): nêu gọn bối cảnh, bài toán, phương pháp đề xuất, tập dữ liệu và kết quả định lượng chính.
3. **Mục lục, Danh mục hình vẽ, Danh mục bảng biểu, Danh mục chữ viết tắt**.
4. **CHƯƠNG 1. GIỚI THIỆU (Introduction)**:
   - Bối cảnh & khoảng trống nghiên cứu (research gap)
   - Câu hỏi nghiên cứu / giả thuyết khoa học
   - Mục tiêu, phạm vi và đóng góp chính của đề tài (2–3 gạch đầu dòng rõ ràng, đo được)
5. **CHƯƠNG 2. TỔNG QUAN TÀI LIỆU / CÁC NGHIÊN CỨU LIÊN QUAN (Related Work)**:
   - Tổng hợp theo **chủ đề hoặc hướng tiếp cận**, KHÔNG liệt kê rời rạc từng bài báo kiểu *"Tác giả A làm X. Tác giả B làm Y."*
   - Có **bảng tổng hợp so sánh** các nghiên cứu trước (`Tác giả & Năm`, `Phương pháp`, `Dữ liệu`, `Ưu điểm`, `Hạn chế`) để dẫn tự nhiên sang đề xuất của nhóm.
6. **CHƯƠNG 3. PHƯƠNG PHÁP NGHIÊN CỨU (Methodology)**:
   - Mô tả kiến trúc / mô hình / thuật toán đề xuất (sơ đồ khối rõ nét + công thức toán bằng OMML `Cambria Math`).
   - Tập dữ liệu, quy trình tiền xử lý, cách chia train/val/test (tránh rò rỉ dữ liệu).
   - Thiết lập thực nghiệm: siêu tham số, phần cứng, chỉ số đánh giá (Accuracy, F1-score, RMSE, MAE, độ trễ, độ phức tạp tính toán...).
7. **CHƯƠNG 4. KẾT QUẢ THỰC NGHIỆM VÀ THẢO LUẬN (Results & Discussion)**:
   - Bảng so sánh kết quả với các mô hình/phương pháp nền (baseline) trên cùng bộ dữ liệu và cùng điều kiện.
   - Phân tích cắt bỏ (**Ablation Study**) hoặc kiểm định ý nghĩa thống kê nếu đề tài có nhiều thành phần cải tiến.
   - **Thảo luận**: Giải thích *vì sao* phương pháp tăng/giảm hiệu năng ở từng trường hợp, phân tích lỗi (Error Analysis) và chỉ rõ **hạn chế của nghiên cứu (Limitations / Threats to Validity)**.
8. **CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG NGHIÊN CỨU TIẾP THEO**:
   - Trả lời thẳng từng câu hỏi nghiên cứu đặt ra ở Chương 1.
9. **TÀI LIỆU THAM KHẢO** (chuẩn IEEE `[1]`, `[2]` hoặc APA 7 — xem [../citation_guide.md](../citation_guide.md), ưu tiên bài báo có **DOI** đã xác minh).

## 4. Độ dài gợi ý
- Báo cáo nghiên cứu chuyên đề môn học: **12–20 trang**.
- Báo cáo tổng kết đề tài NCKH sinh viên: **30–60 trang**.
- Bài báo tóm tắt định dạng hội nghị: **6–10 trang**.

## 5. Tiêu chí Rubric thường gặp
- **Tính cấp thiết & rõ ràng của khoảng trống nghiên cứu** (15%).
- **Chất lượng tổng quan tài liệu & trích dẫn thật** (20%): Nguồn cập nhật, uy tín (IEEE, ACM, Springer, Elsevier, arXiv đã xuất bản), tổng hợp có so sánh.
- **Độ chặt chẽ của phương pháp & tính tái lập** (25%): Công thức chuẩn, mô tả đủ chi tiết dữ liệu và tham số để người khác chạy lại được.
- **Kết quả định lượng & phân tích thảo luận khách quan** (25%): Có baseline đối chứng, phân tích cả trường hợp thất bại/hạn chế.
- **Trình bày chuẩn học thuật & tỷ lệ trùng lặp thấp** (15%).

## 6. Các bẫy dễ mất điểm
- **Bịa bài báo khoa học, bịa tên tác giả hoặc bịa DOI**: Lỗi chí mạng khiến hội đồng loại thẳng bài. Mọi bài báo trích dẫn đều phải tra cứu xác minh qua `search_web` (hoặc nguồn người dùng cung cấp) và kiểm tra đúng năm, tên tạp chí/hội nghị, DOI.
- **Rò rỉ dữ liệu thực nghiệm (Data Leakage)** hoặc so sánh khập khiễng (lấy số liệu từ bài báo khác chạy trên tập dữ liệu khác mà không ghi chú rõ).
- **Tổng quan tài liệu viết kiểu liệt kê tóm tắt từng bài**: Thiếu mạch tổng hợp và không chỉ ra mối liên hệ với đề tài.
- **Thảo luận chỉ đọc lại con số trong bảng**: Phải giải thích cơ chế đằng sau con số và nêu rõ giới hạn áp dụng.
- **Không thống nhất kiểu trích dẫn**: Trong bài ghi `[1]` theo IEEE nhưng cuối bài lại xếp theo chữ cái kiểu APA.

## 7. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu nêu khoảng trống nghiên cứu**:
  > *"Các mô hình phát hiện gian lận dựa trên luật tĩnh dễ bỏ sót những kịch bản biến thể mới, trong khi mô hình học sâu có độ chính xác cao hơn lại đòi hỏi chi phí suy luận lớn trên thiết bị biên. Nghiên cứu này khảo sát hướng kết hợp đặc trưng thống kê nhẹ với mô hình cây tăng cường độ dốc nhằm cân bằng giữa chỉ số F1 và thời gian phản hồi."*
- **Dẫn vào bảng kết quả thực nghiệm**:
  > *"Bảng 4.1 đối chiếu độ chính xác, chỉ số Macro-F1 và thời gian suy luận trung bình của mô hình đề xuất với hai mô hình nền trên cùng tập kiểm thử 2.400 mẫu."*
- **Kết luận trung thực kèm giới hạn**:
  > *"Kết quả thực nghiệm cho thấy phương pháp đề xuất cải thiện Macro-F1 thêm 2,8 điểm phần trăm so với mô hình nền mạnh nhất trong khi giảm thời gian suy luận xuống dưới 15 ms mỗi mẫu. Tuy nhiên, tập dữ liệu thử nghiệm mới thu thập trong phạm vi một học kỳ nên cần tiếp tục đánh giá độ ổn định trên dữ liệu đa nguồn ở các nghiên cứu sau."*
