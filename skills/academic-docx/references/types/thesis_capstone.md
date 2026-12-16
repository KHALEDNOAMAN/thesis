# Khóa luận / Luận văn tốt nghiệp (`thesis_capstone`)

## 1. Khi nào dùng
- Áp dụng cho **Khóa luận tốt nghiệp đại học**, **Đồ án tốt nghiệp**, **Luận văn tốt nghiệp** hoặc **Đề án capstone cuối khóa** bảo vệ trước hội đồng chuyên môn của đơn vị đào tạo.
- Đặc trưng: quy mô lớn, tích hợp đồng thời năng lực tổng quan tài liệu, thiết kế phương pháp hoặc kiến trúc hệ thống, thực nghiệm kiểm chứng định lượng (hoặc kiểm thử toàn diện sản phẩm) và đối chiếu chặt chẽ với câu hỏi nghiên cứu ban đầu.

## 2. Profile định dạng khuyến nghị
- **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)) bám sát quy chế khóa luận của khoa/trường:
  - Khổ A4 (`21.0 x 29.7 cm`), `Times New Roman 13 pt`, căn đều 2 biên (`Justify`), thụt đầu dòng `1.27 cm`, giãn dòng `1.3` đến `1.5 lines` tùy quy định đơn vị đào tạo (luôn soi template chính thức bằng [../../scripts/inspect_docx.py](../../scripts/inspect_docx.py) nếu khoa/trường phát sẵn).
  - Lề phổ biến để đóng bìa cứng mạ chữ vàng: Trên `3.0-3.5 cm`, Dưới `2.5-3.0 cm`, Trái `3.5 cm`, Phải `2.0 cm`.
  - Phân tách rõ 2 Section đánh số trang: phần đầu đánh số La Mã thường (`i, ii, iii...`) từ sau trang bìa lót; phần nội dung chính đánh số Ả Rập (`1, 2, 3...`) bắt đầu từ Chương 1.
  - Bắt buộc chạy cổng kiểm định `--genre thesis_capstone --strict` của [../../scripts/check_docx.py](../../scripts/check_docx.py) để kiểm tra song ánh trích dẫn và cấu trúc chương.

## 3. Cấu trúc chương mục chuẩn (Khung 5 chương học thuật)
1. **Phần thủ tục đầu bài (La Mã `i, ii, iii...`)**:
   - Trang bìa ngoài (Tên đơn vị đào tạo `TRƯỜNG ĐẠI HỌC ABC`, `KHOA XYZ`, `KHÓA LUẬN TỐT NGHIỆP`, tên đề tài, giảng viên hướng dẫn đúng học vị `TS.`/`ThS.`, họ tên và MSSV sinh viên, địa danh và năm).
   - Trang bìa lót, Phiếu nhận xét của giảng viên hướng dẫn, Phiếu nhận xét của giảng viên phản biện (theo biểu mẫu đơn vị).
   - Lời cảm ơn (ngắn gọn 1-2 đoạn, mộc mạc) và Lời cam đoan (chữ ký tác giả gọn trên một trang).
   - **Tóm tắt (Tiếng Việt)** và **Abstract (Tiếng Anh)** (~200-300 từ kèm 3-5 từ khóa): nêu bối cảnh, mục tiêu, phương pháp, kết quả chính và đóng góp.
   - Mục lục, Danh mục hình vẽ, Danh mục bảng biểu, Danh mục chữ viết tắt (tạo bằng trường động Word `TOC`, `TOF`).
2. **CHƯƠNG 1. MỞ ĐẦU / GIỚI THIỆU ĐỀ TÀI**:
   - `1.1` Đặt vấn đề và tính cấp thiết (lý luận và thực tiễn)
   - `1.2` Mục tiêu nghiên cứu (tổng quát và 3-4 mục tiêu cụ thể đo đếm được)
   - `1.3` Đối tượng, phạm vi và giới hạn nghiên cứu
   - `1.4` Phương pháp nghiên cứu và quy trình thực hiện
   - `1.5` Đóng góp chính và bố cục khóa luận
3. **CHƯƠNG 2. TỔNG QUAN TÀI LIỆU VÀ CƠ SỞ LÝ THUYẾT**:
   - `2.1` Hệ thống khái niệm, mô hình hoặc nền tảng lý thuyết liên quan trực tiếp đến đề tài
   - `2.2` Tổng hợp các nghiên cứu hoặc hệ thống trước đây theo nhóm chủ đề, kèm **bảng so sánh tổng hợp** (`Tác giả & Năm`, `Cách tiếp cận`, `Dữ liệu / Phạm vi`, `Kết quả chính`, `Khoảng trống còn lại`)
   - `2.3` Khoảng trống nghiên cứu và định hướng giải quyết của đề tài
4. **CHƯƠNG 3. PHƯƠNG PHÁP NGHIÊN CỨU / PHÂN TÍCH VÀ THIẾT KẾ**:
   - *Nhánh nghiên cứu định lượng / AI / Khoa học dữ liệu*: Kiến trúc mô hình đề xuất (sơ đồ + công thức OMML chuẩn ISO 80000-2), quy trình thu thập và tiền xử lý dữ liệu, thiết lập thực nghiệm và tiêu chí đánh giá.
   - *Nhánh kỹ thuật phần mềm / Hệ thống*: Đặc tả yêu cầu chức năng và phi chức năng (`FR`/`NFR`), sơ đồ Use Case, thiết kế kiến trúc, thiết kế cơ sở dữ liệu (ERD + từ điển dữ liệu) và ma trận truy vết `REQ <-> UC <-> ERD <-> TestCase`.
5. **CHƯƠNG 4. KẾT QUẢ THỰC NGHIỆM / CÀI ĐẶT VÀ THẢO LUẬN**:
   - Trình bày môi trường thực nghiệm hoặc triển khai, số liệu định lượng đối chứng với phương pháp nền (baseline) hoặc kết quả kiểm thử hệ thống đầy đủ kịch bản biên.
   - Phân tích chuyên sâu nguyên nhân kết quả, kiểm định ý nghĩa thống kê (nếu là đề tài định lượng), phân tích lỗi (Error Analysis) và nhận diện rõ các mối đe dọa đến độ giá trị (Threats to Validity).
6. **CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN**:
   - Đối chiếu từng mục tiêu ở Chương 1 với kết quả thực tế đạt được ở Chương 4.
   - Thẳng thắn nêu 2-3 hạn chế của khóa luận và đề xuất hướng phát triển khả thi.
7. **TÀI LIỆU THAM KHẢO** (chuẩn **APA 7** hoặc **IEEE** xuyên suốt, tối thiểu 15-30 nguồn thật đã xác minh và ánh xạ 1-1 với trích dẫn trong bài) và **PHỤ LỤC** (bảng hỏi, dữ liệu bổ sung, tài liệu cài đặt hoặc bộ kiểm thử chi tiết).

## 4. Độ dài gợi ý
- Khóa luận tốt nghiệp đại học: **50-80 trang** nội dung chính (không tính bìa, phần đầu La Mã, TLTK và Phụ lục).
- Luận văn thạc sĩ: **70-100 trang** nội dung chính.
- Phân bổ cân đối: Chương 1 (~10%), Chương 2 (~25%), Chương 3 (~25%), Chương 4 (~30%), Chương 5 (~10%).

## 5. Tiêu chí Rubric thường gặp
- **Tính rõ ràng của bài toán và đóng góp khoa học/ứng dụng** (15-20%): Mục tiêu cụ thể, phạm vi hợp lý, có giá trị thực tiễn hoặc học thuật rõ ràng.
- **Chất lượng tổng quan tài liệu và nguồn trích dẫn thật** (20%): Nguồn cập nhật, phản biện được nghiên cứu trước, không chép giáo trình dài dòng.
- **Độ chặt chẽ của phương pháp / thiết kế và tính tái lập** (25-30%): Quy trình minh bạch, công thức và sơ đồ đồng nhất, dữ liệu hoặc mã nguồn tái lập được.
- **Kết quả đánh giá, thảo luận và tính trung thực khoa học** (20-25%): Có đối chứng baseline hoặc bộ test case đa dạng, phân tích được cả hạn chế.
- **Hình thức chuẩn quy chế và chống đạo văn** (10-15%): Đúng biểu mẫu, tỷ lệ trùng lặp thấp theo ngưỡng đơn vị, 0 lỗi mục lục và song ánh trích dẫn.

## 6. Các bẫy dễ mất điểm
- **Mất liên kết giữa Chương 1, Chương 3 và Chương 5**: Chương 1 đặt 4 mục tiêu nhưng Chương 4 chỉ kiểm chứng 2 mục tiêu, hoặc Chương 5 kết luận những kết quả chưa từng chứng minh ở Chương 4.
- **Chương 2 biến thành tập hợp định nghĩa giáo khoa rời rạc**: Liệt kê dài hàng chục trang các khái niệm cơ bản mà không gắn với bài toán của đề tài và thiếu bảng so sánh các nghiên cứu trước.
- **Lệch chuẩn trích dẫn hoặc không song ánh với TLTK**: Trích dẫn trong bài thiếu ở danh mục cuối bài, hoặc nhồi thêm 20 nguồn vào danh mục nhưng không hề trích trong thân bài.
- **Trình bày thiếu đồng bộ trên văn bản dài**: Nhảy cấp Heading, bảng gãy đôi không lặp tiêu đề, chú thích bảng đặt nhầm dưới bảng, lỗi font fallback CJK khi xuất PDF in ấn.
- **Không tách biệt dữ liệu huấn luyện và kiểm thử hoặc thiếu giải thích giới hạn**: Hội đồng phản biện rất hay chất vấn về rò rỉ dữ liệu, kích thước mẫu nhỏ và điều kiện áp dụng thực tế.

## 7. Nguồn tham khảo & tiêu chuẩn đã xác minh
Xem đầy đủ trong [../quick_sources.toml](../quick_sources.toml) và [../deep_regulations.md](../deep_regulations.md):
- Creswell, J. W., & Creswell, J. D. (2023). *Research Design: Qualitative, Quantitative, and Mixed Methods Approaches* (6th ed.). SAGE Publications. (ISBN `978-1-0718-1794-0`).
- American Psychological Association. (2020). *Publication Manual of the American Psychological Association* (7th ed.). American Psychological Association. (ISBN `978-1-4338-3216-1`).
- International Organization for Standardization. (2019). *ISO 80000-2:2019 Quantities and units - Part 2: Mathematics*. ISO.
- Vũ Cao Đàm. (2005). *Phương pháp luận nghiên cứu khoa học* (Tái bản lần thứ 11). NXB Khoa học và Kỹ thuật.

## 8. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu đặt vấn đề ở Chương 1**:
  > *"Trong quá trình vận hành các hệ thống quản lý học vụ quy mô vừa, dữ liệu đăng ký môn học thường phân tán giữa nhiều bảng tính cục bộ nên khó phát hiện xung đột lịch kịp thời. Khóa luận này thiết kế và đánh giá một quy trình xử lý tự động kết hợp kiểm tra ràng buộc và cảnh báo sớm nhằm giảm thời gian tổng hợp lịch thi của bộ phận đào tạo."*
- **Chuyển tiếp từ Chương 2 sang Chương 3**:
  > *"Bảng 2.2 cho thấy các nghiên cứu trước chủ yếu xử lý tốt dữ liệu có cấu trúc ổn định nhưng còn chậm khi số lượng ràng buộc tăng theo từng học kỳ. Trên cơ sở khoảng trống đó, Chương 3 trình bày mô hình biểu diễn ràng buộc và thuật toán xếp lịch đề xuất của khóa luận."*
- **Kết luận thẳng thắn ở Chương 5**:
  > *"Đối chiếu với ba mục tiêu đặt ra ở Chương 1, hệ thống đã hoàn thành đầy đủ mô-đun nhập dữ liệu, bộ kiểm tra trùng lịch và giao diện xuất báo cáo, đồng thời rút ngắn thời gian xếp lịch thử nghiệm trên bộ dữ liệu 1.200 lớp học phần xuống dưới 45 giây. Do dữ liệu thử nghiệm mới lấy trong phạm vi hai học kỳ gần nhất, hiệu năng của thuật toán khi bổ sung ràng buộc phòng thí nghiệm chuyên dụng cần tiếp tục được kiểm chứng ở giai đoạn sau."*
