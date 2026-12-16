# Báo cáo đồ án phần mềm / Web / Mobile / CSDL (`software_project_report`)

## 1. Khi nào dùng
- Dùng cho **Đồ án môn học**, **Đồ án 1**, **Đồ án 2**, **Đồ án ứng dụng**, **Đồ án tốt nghiệp** xây dựng hệ thống phần mềm (Web App, Mobile App, Desktop, hệ quản trị CSDL, ứng dụng tích hợp AI/ML).
- Khác với tiểu luận lý thuyết, đồ án phần mềm đòi hỏi **tính nhất quán kỹ thuật xuyên suốt**: danh sách yêu cầu ở Chương 3 phải khớp sơ đồ Use Case, khớp bảng CSDL (ERD), khớp màn hình cài đặt và khớp bảng Test Case ở Chương 4.

## 2. Profile định dạng khuyến nghị
- **Profile A** ([../profile_formal_report.md](../profile_formal_report.md)) theo mẫu báo cáo chính thức của khoa/trường:
  - Clone template của khoa/trường nếu có (ví dụ `Template_VN.dotx` / `Template_EN.docx`; thông số thường gặp: A4, lề `T=3.5, B=3.0, L=3.5, R=2.0 cm`, `Times New Roman 13 pt`, giãn dòng `1.3–1.5`, ưu tiên template của đơn vị nếu có).
  - Bắt buộc có đủ: Trang bìa ngoài & bìa lót, Lời cảm ơn, Lời cam đoan, Tóm tắt, Mục lục, Danh mục hình vẽ, Danh mục bảng biểu, Danh mục chữ viết tắt (tạo tự động bằng `STYLEREF`/`SEQ` và `TOC`/`TOF`).
  - Đối chiếu thông báo giảng viên để xác nhận có cần thêm trang *Nhận xét của Giảng viên hướng dẫn* / *Nhận xét của Giảng viên phản biện* và bảng *Phân công công việc thành viên nhóm* hay không.

## 3. Cấu trúc chương mục chuẩn (Khung 5 chương phổ biến)
1. **Phần đầu (La Mã `i, ii, iii...`)**: Bìa ngoài, Bìa lót, Lời cảm ơn, Lời cam đoan, Tóm tắt, Mục lục, Danh mục hình vẽ, Danh mục bảng biểu, Danh mục chữ viết tắt.
2. **CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI**:
   - `1.1` Đặt vấn đề / Lý do chọn đề tài
   - `1.2` Mục tiêu đề tài (tổng quát & cụ thể)
   - `1.3` Đối tượng và phạm vi hệ thống (nêu rõ chức năng nào làm và chức năng nào ngoài phạm vi)
   - `1.4` Phương pháp thực hiện và kế hoạch phân công nhóm
   - `1.5` Bố cục báo cáo
3. **CHƯƠNG 2. CƠ SỞ LÝ THUYẾT VÀ CÔNG NGHỆ SỬ DỤNG**:
   - `2.1` Khảo sát bài toán / các hệ thống tương tự (bảng so sánh tính năng thực tế)
   - `2.2` Kiến trúc và khái niệm nền tảng (ví dụ REST API, MVC/Clean Architecture, JWT, chuẩn hóa 3NF...)
   - `2.3` Công nghệ và công cụ lựa chọn (ngôn ngữ, framework, DBMS, môi trường triển khai kèm lý do chọn thực tế, không chép quảng cáo từ trang chủ)
4. **CHƯƠNG 3. PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG**:
   - `3.1` Đặc tả yêu cầu chức năng (Functional Requirements) và phi chức năng (Non-Functional Requirements: hiệu năng, bảo mật, responsive)
   - `3.2` Mô hình hóa hệ thống: Sơ đồ Use Case tổng quát + đặc tả các Use Case chính, Sơ đồ lớp (Class Diagram) hoặc Sơ đồ tuần tự (Sequence Diagram) cho luồng nghiệp vụ trọng tâm
   - `3.3` Thiết kế cơ sở dữ liệu: Mô hình thực thể kết hợp (ERD), sơ đồ quan hệ bảng, từ điển dữ liệu (tên cột, kiểu dữ liệu, khóa chính/ngoại, ràng buộc)
   - `3.4` Thiết kế kiến trúc hệ thống và giao diện người dùng (wireframe/luồng màn hình)
5. **CHƯƠNG 4. CÀI ĐẶT VÀ KIỂM THỬ HỆ THỐNG**:
   - `4.1` Môi trường cài đặt, cấu trúc thư mục mã nguồn và hướng dẫn chạy
   - `4.2` Giao diện và luồng hoạt động các chức năng chính (ảnh chụp thật rõ nét kèm `Caption` động `Hình 4.x`)
   - `4.3` Một số đoạn mã nguồn tiêu biểu: **giới hạn tối đa 3–5 đoạn ngắn (15–35 dòng/đoạn)** thể hiện logic cốt lõi (xác thực, truy vấn quan trọng, thuật toán chính) định dạng `Consolas 9.5 pt` có viền mảnh; không dán toàn bộ source code vào thân báo cáo
   - `4.4` Kiểm thử hệ thống: Bảng **Test Case** (`Mã TC`, `Chức năng`, `Dữ liệu đầu vào`, `Kết quả kỳ vọng`, `Kết quả thực tế`, `Đánh giá Pass/Fail`) phủ cả luồng đúng và ngoại lệ
6. **CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN**:
   - `5.1` Kết quả đạt được (đối chiếu trực tiếp với mục tiêu ở Chương 1)
   - `5.2` Hạn chế hiện tại của hệ thống
   - `5.3` Hướng mở rộng trong tương lai
7. **TÀI LIỆU THAM KHẢO** (tài liệu chính thức của framework/CSDL, sách kỹ thuật, bài báo — chuẩn APA 7 hoặc IEEE) và **PHỤ LỤC** (nếu có tài liệu cài đặt chi tiết hoặc danh sách API đầy đủ).

## 4. Độ dài gợi ý
- Đồ án môn học (Web, CSDL, CNPM): **25–45 trang**.
- Đồ án 1 / Đồ án 2 / Khóa luận tốt nghiệp: **45–80 trang**.

## 5. Tiêu chí Rubric thường gặp
- **Phân tích yêu cầu & thiết kế đồng bộ** (25–30%): Use Case, ERD, Sequence và UI khớp tên thực thể/tác nhân với nhau.
- **Độ hoàn thiện cài đặt & bằng chứng sản phẩm thật** (30–35%): Ảnh chụp giao diện thực tế, luồng chạy được, kiến trúc rõ ràng.
- **Kiểm thử nghiêm túc** (15–20%): Bảng Test Case chi tiết, có test trường hợp lỗi (nhập sai mật khẩu, thiếu trường bắt buộc, phân quyền trái phép).
- **Trình bày & trích dẫn đúng mẫu Khoa** (15–20%): Sơ đồ rõ chữ, bảng biểu không vỡ trang, mục lục/danh mục hình-bảng khớp số trang.

## 6. Các bẫy dễ mất điểm
- **Sơ đồ mờ, vỡ chữ hoặc sai chuẩn UML/ERD**: Xuất ảnh sơ đồ ở độ phân giải cao (PNG 200–300 DPI hoặc vector từ Draw.io/Mermaid/PlantUML), không chụp ảnh màn hình thu nhỏ.
- **Không đồng nhất giữa thiết kế và sản phẩm thật**: ERD vẽ bảng `users` nhưng từ điển dữ liệu lại ghi `tbl_account`, hoặc Chương 3 có chức năng thanh toán nhưng Chương 4 không cài đặt và không ghi nhận ở mục hạn chế.
- **Dán hàng trăm dòng code boilerplate vào Chương 4**: Làm loãng báo cáo và bị trừ điểm trình bày. Chỉ chọn vài đoạn logic cốt lõi (tối đa 3–5 đoạn ngắn), phần còn lại dẫn về kho mã nguồn hoặc Phụ lục.
- **Bảng Test Case làm cho có (toàn bộ 100% happy path)**: Thiếu kiểm thử phân quyền, kiểm thử dữ liệu biên và kiểm thử responsive/trình duyệt.
- **Chương 2 biến thành bách khoa toàn thư chép từ Wikipedia**: Chỉ trình bày đúng các công nghệ thật sự có dùng trong dự án, kèm lý do chọn.

## 7. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu đặt vấn đề**:
  > *"Tại nhiều cửa hàng quy mô nhỏ, việc theo dõi tồn kho và lập hóa đơn vẫn thực hiện rời rạc trên sổ tay hoặc bảng tính đơn lẻ, dễ phát sinh sai lệch khi cập nhật đồng thời. Đề tài xây dựng ứng dụng quản lý bán hàng trên nền web nhằm chuẩn hóa quy trình nhập xuất kho, phân quyền nhân viên và thống kê doanh thu theo thời gian thực."*
- **Chuyển ý sang bảng Test Case**:
  > *"Sau khi hoàn thiện các mô-đun chức năng, nhóm tiến hành kiểm thử hộp đen trên môi trường cục bộ với 18 kịch bản bao gồm cả thao tác hợp lệ và các tình huống nhập liệu sai. Bảng 4.2 tổng hợp kết quả kiểm thử của nhóm chức năng xác thực và quản lý đơn hàng."*
- **Kết luận trung thực**:
  > *"Hệ thống đã đáp ứng đủ 4 nhóm chức năng cốt lõi đặt ra ở Chương 1, vận hành ổn định trên trình duyệt máy tính và thiết bị di động. Tuy vậy, ứng dụng hiện mới dừng ở cổng thanh toán mô phỏng và chưa tích hợp đồng bộ hóa đa chi nhánh; đây là hai hạng mục nhóm dự kiến triển khai ở giai đoạn tiếp theo."*
