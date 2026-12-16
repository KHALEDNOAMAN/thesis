# Tổng quan tài liệu hệ thống / PRISMA Literature Review (`literature_review`)

## 1. Khi nào dùng
- Áp dụng cho **bài tổng quan tài liệu hệ thống (Systematic Literature Review - SLR)**, **tổng quan phạm vi (Scoping Review)**, **bài báo tổng quan chuyên đề (Survey Paper)** hoặc **chương Tổng quan tài liệu chuyên sâu** yêu cầu quy trình tìm kiếm, sàng lọc và tổng hợp minh bạch theo chuẩn **PRISMA 2020**.
- Đặc trưng: không thực hiện thí nghiệm mới trên hệ thống tự xây mà **tổng hợp, phân loại, đối chiếu và đánh giá phê phán** các nghiên cứu sơ cấp đã công bố để trả lời bộ câu hỏi tổng quan và chỉ rõ khoảng trống nghiên cứu.

## 2. Profile định dạng khuyến nghị
- **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)):
  - Khổ A4, `Times New Roman 13 pt`, giãn dòng `1.3-1.5 lines`, căn đều 2 biên (`Justify`), thụt đầu dòng `1.27 cm`, lề chuẩn `T=3.0, B=3.0, L=3.5, R=2.0 cm` (ưu tiên template riêng của khoa/trường nếu có).
  - Bắt buộc có **Tóm tắt / Abstract có cấu trúc** (Bối cảnh, Mục tiêu, Nguồn dữ liệu, Tiêu chí chọn lọc, Kết quả tổng hợp, Giới hạn) và **Mục lục tự động**.
  - Chuẩn trích dẫn **APA 7** hoặc **IEEE** nhất quán xuyên suốt; ưu tiên ghi đủ **DOI** cho mọi bài báo đưa vào tổng hợp.

## 3. Cấu trúc chương mục chuẩn (Khung PRISMA 2020)
1. **Trang bìa, Tóm tắt (Tiếng Việt) & Abstract (Tiếng Anh), Mục lục, Danh mục hình vẽ và bảng biểu**.
2. **CHƯƠNG 1. MỞ ĐẦU (Introduction)**:
   - Bối cảnh chủ đề và lý do cần thực hiện một tổng quan hệ thống vào thời điểm hiện tại.
   - Đánh giá ngắn gọn các bài tổng quan trước đó để chứng minh bài viết không trùng lặp.
   - Bộ **Câu hỏi nghiên cứu (Research Questions: RQ1, RQ2, RQ3)** theo khung PICO / PICOC hoặc SPIDER.
3. **CHƯƠNG 2. PHƯƠNG PHÁP TỔNG QUAN HỆ THỐNG (Methodology)**:
   - **Nguồn cơ sở dữ liệu**: liệt kê rõ từng CSDL học thuật đã tra cứu (Scopus, Web of Science, IEEE Xplore, ACM Digital Library, PubMed, ScienceDirect...) kèm **ngày tìm kiếm cuối cùng**.
   - **Chuỗi tìm kiếm Boolean (`Search String`)**: trình bày nguyên văn cú pháp tìm kiếm trong bảng hoặc khung `Consolas` để người đọc có thể chạy lại y hệt.
   - **Bảng Tiêu chí Chọn lọc (Inclusion Criteria - IC) và Loại trừ (Exclusion Criteria - EC)**: quy định cụ thể về khoảng năm xuất bản, ngôn ngữ, loại bài báo phản biện, đối tượng và tính sẵn có toàn văn.
   - **Quy trình sàng lọc và Sơ đồ luồng PRISMA 2020**: thể hiện đầy đủ 4 bước (`Identification` -> `Screening` -> `Eligibility` -> `Included`) với con số cộng trừ khớp 100% và lý do loại trừ rõ ràng ở bước đánh giá toàn văn.
   - **Trích xuất dữ liệu và Đánh giá chất lượng nghiên cứu (Quality Assessment)**: bảng tiêu chí chấm điểm độ tin cậy của từng bài sơ cấp.
4. **CHƯƠNG 3. KẾT QUẢ TỔNG HỢP VÀ PHÂN LOẠI (Results & Synthesis)**:
   - **Thống kê mô tả tập bài được chọn**: phân bố số bài theo năm xuất bản, nguồn tạp chí/hội nghị, khu vực địa lý hoặc tập dữ liệu sử dụng (biểu đồ sạch + chú thích động bên dưới).
   - **Bảng tổng hợp đặc trưng các nghiên cứu chính (Summary Matrix)**: gồm các cột `Nghiên cứu (Tác giả, Năm)`, `Hướng tiếp cận / Mô hình`, `Tập dữ liệu / Mẫu`, `Chỉ số đánh giá`, `Kết quả chính`, `Hạn chế`.
   - **Tổng hợp theo từng chủ đề / trả lời lần lượt RQ1, RQ2, RQ3**: xây dựng bảng phân loại (Taxonomy) so sánh các trường phái phương pháp, KHÔNG liệt kê rời rạc từng bài báo theo thứ tự thời gian.
5. **CHƯƠNG 4. THẢO LUẬN, KHOẢNG TRỐNG NGHIÊN CỨU VÀ HẠN CHẾ (Discussion)**:
   - Phân tích xu hướng nổi bật, điểm đồng thuận và mâu thuẫn giữa các nhóm nghiên cứu.
   - Chỉ rõ **3-4 khoảng trống nghiên cứu (Research Gaps)** cụ thể gắn với bằng chứng từ bảng tổng hợp.
   - **Mối đe dọa đến độ giá trị (Threats to Validity / Limitations)**: thiên lệch xuất bản (publication bias), giới hạn ngôn ngữ, bỏ sót tài liệu xám (grey literature) hoặc sai lệch khi mã hóa chủ đề.
6. **CHƯƠNG 5. KẾT LUẬN (Conclusion)**:
   - Tóm lược câu trả lời ngắn gọn cho từng `RQ` và gợi ý định hướng nghiên cứu kế tiếp.
7. **TÀI LIỆU THAM KHẢO**:
   - Đầy đủ 100% nghiên cứu đã chọn vào tập tổng hợp và các tài liệu phương pháp luận (PRISMA 2020), đảm bảo song ánh trích dẫn tuyệt đối.

## 4. Độ dài gợi ý
- Tiểu luận / báo cáo tổng quan tài liệu môn học (15-30 bài sơ cấp): **15-25 trang**.
- Bài tổng quan hệ thống chuyên sâu / chương khóa luận (30-60 bài sơ cấp): **25-45 trang**.

## 5. Tiêu chí Rubric thường gặp
- **Tính minh bạch và tái lập của quy trình tìm kiếm PRISMA** (25%): Đủ chuỗi Boolean, danh sách CSDL, bảng IC/EC và sơ đồ luồng khớp số học.
- **Chiều sâu tổng hợp và phân loại theo chủ đề (Synthesis, không chỉ Summary)** (30%): So sánh chéo được giữa các nghiên cứu thay vì tóm tắt từng bài độc lập.
- **Đánh giá phê phán và nhận diện khoảng trống nghiên cứu** (20%): Nêu rõ điểm yếu phương pháp luận của các nghiên cứu hiện có và giới hạn của chính bài tổng quan.
- **Độ xác thực 100% của nguồn trích dẫn và định dạng học thuật** (25%): Không bịa bài báo/DOI, bảng tổng hợp rõ ràng, song ánh trích dẫn sạch lỗi.

## 6. Các bẫy dễ mất điểm
- **Sơ đồ PRISMA cộng trừ không khớp**: Ví dụ ghi tìm thấy 420 bài, loại 80 bài trùng lặp nhưng bước sàng lọc lại ghi 350 bài (lệch 10 bài). Luôn kiểm tra đẳng thức số học ở mọi nhánh bằng Python trước khi vẽ sơ đồ.
- **Viết tổng quan kiểu "nhật ký đọc sách"**: Mỗi đoạn chỉ tóm tắt một bài (`Nguyễn (2021) làm A. Trần (2022) làm B. Lê (2023) làm C.`) mà không so sánh, nhóm chủ đề hay đối chiếu kết quả.
- **Bịa bài báo, ghép sai năm hoặc bịa mã DOI**: Lỗi nghiêm trọng nhất trong tổng quan tài liệu; mọi bài sơ cấp đều phải có nguồn gốc thật đã kiểm chứng qua CSDL học thuật hoặc tệp người dùng cung cấp.
- **Không ghi lý do loại trừ ở giai đoạn đọc toàn văn**: Theo PRISMA 2020, phải ghi rõ bao nhiêu bài bị loại vì sai đối tượng, bao nhiêu bài thiếu dữ liệu định lượng, bao nhiêu bài trùng tập dữ liệu.
- **Bỏ qua bước đánh giá chất lượng và thiên lệch**: Chỉ trích dẫn kết quả của bài sơ cấp mà không xét cỡ mẫu, độ tin cậy thiết kế hay thiên lệch ngôn ngữ.

## 7. Nguồn tham khảo & tiêu chuẩn đã xác minh
- Page, M. J., McKenzie, J. E., Bossuyt, P. M., Boutron, I., Hoffmann, T. C., Mulrow, C. D., Shamseer, L., Tetzlaff, J. M., Akl, E. A., Brennan, S. E., Chou, R., Glanville, J., Grimshaw, J. M., Hróbjartsson, A., Lalu, M. M., Li, T., Loder, E. W., Mayo-Wilson, E., McDonald, S., McGuinness, L. A., Stewart, L. A., Thomas, J., Tricco, A. C., Welch, V. A., Whiting, P., & Moher, D. (2021). *The PRISMA 2020 statement: An updated guideline for reporting systematic reviews*. BMJ. https://doi.org/10.1136/bmj.n71
- Creswell, J. W., & Creswell, J. D. (2023). *Research Design: Qualitative, Quantitative, and Mixed Methods Approaches* (6th ed.). SAGE Publications. (ISBN `978-1-0718-1794-0`).
- American Psychological Association. (2020). *Publication Manual of the American Psychological Association* (7th ed.). American Psychological Association. (ISBN `978-1-4338-3216-1`).

## 8. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu nêu mục tiêu tổng quan**:
  > *"Trong năm năm gần đây, số lượng công trình ứng dụng học máy vào dự báo rủi ro tín dụng tăng nhanh nhưng tiêu chí đánh giá và bộ dữ liệu sử dụng giữa các nhóm nghiên cứu chưa đồng nhất. Bài viết này tiến hành tổng quan hệ thống theo khung PRISMA 2020 nhằm phân loại các nhóm mô hình chính, đối chiếu hiệu năng báo cáo và xác định những khoảng trống còn bỏ ngỏ."*
- **Dẫn vào sơ đồ sàng lọc PRISMA**:
  > *"Truy vấn thực hiện ngày 12/10/2025 trên ba cơ sở dữ liệu Scopus, IEEE Xplore và ACM Digital Library thu về 318 bản ghi ban đầu. Sau khi loại 64 bản ghi trùng lặp và sàng lọc hai vòng theo bộ tiêu chí ở Bảng 2.1, 32 nghiên cứu đạt điều kiện được đưa vào tổng hợp chính thức như trình bày tại Hình 2.1."*
- **Kết luận nêu giới hạn tổng quan**:
  > *"Kết quả tổng hợp 32 nghiên cứu cho thấy các mô hình cây tăng cường độ dốc vẫn chiếm ưu thế về khả năng diễn giải và độ ổn định trên dữ liệu bảng, trong khi mạng nơ-ron sâu chỉ vượt trội khi kết hợp thêm dữ liệu chuỗi giao dịch dài. Do phạm vi tìm kiếm giới hạn trong các bài báo tiếng Anh có bình duyệt, kết quả tổng hợp có thể chưa phản ánh hết các nghiên cứu thực nghiệm công bố bằng ngôn ngữ bản địa."*
