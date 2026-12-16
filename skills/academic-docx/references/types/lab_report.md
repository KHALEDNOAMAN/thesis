# Báo cáo thực hành / Phiếu nộp bài Lab (`lab_report`)

## 1. Khi nào dùng
- Dùng cho bài nộp thực hành theo tuần/buổi (Lab 1 đến Lab 10) của các môn kỹ thuật: Phương pháp lập trình (C/C++/Java/Python), Cấu trúc dữ liệu, Cơ sở dữ liệu, Hệ điều hành, Lập trình Web, Mạng máy tính, Điện tử cơ bản.
- Phân làm 2 trường hợp thực tế:
  1. **Giảng viên phát sẵn Phiếu nộp bài Lab** (như `Phieu_nop_bai_Lab5.docx`, `Phieu_nop_bai_Lab8_Struct.docx` của Bộ môn Kỹ thuật phần mềm, Khoa CNTT TDTU).
  2. **Sinh viên tự tạo báo cáo thực hành từ đầu** theo đề bài PDF (`Lab*.pdf`).

## 2. Profile định dạng khuyến nghị
- **Trường hợp có mẫu phiếu Lab của GV**: Luôn soi mẫu bằng [../../scripts/inspect_docx.py](../../scripts/inspect_docx.py) và giữ nguyên cấu trúc phiếu. Thông số thực tế đo từ mẫu TDTU (`Phieu_nop_bai_Lab5.docx`, `Phieu_nop_bai_Lab8_Struct.docx`):
  - Khổ A4 (`21.00 × 29.70 cm`), lề đều `1.59 cm` bốn cạnh (bề rộng nội dung `17.82 cm`), có Header/Footer.
  - Đầu phiếu ghi rõ: Tên trường, Khoa/Bộ môn, Môn học & Mã môn, `PHIẾU NỘP BÀI`, `LAB X: <Tên bài>`, `Họ và tên sinh viên`, `MSSV`, `Lớp/Nhóm thực hành`, `Ngày nộp`.
  - Mã nguồn đặt bằng `Consolas` (`9.5–10.5 pt`), mỗi bài chia rõ `Heading 1` / `Heading 2`.
- **Trường hợp tự lập từ đầu**: Dùng **Profile B** ([../profile_compact_answer.md](../profile_compact_answer.md)) với khổ A4 lề `1.05 / 1.60 cm` (`17.80 cm`), `Times New Roman 12 pt`, khung mã nguồn `Consolas 9.5 pt` viền mảnh, khung ảnh kết quả chạy chương trình nét đứt kèm `Caption` động `Hình X.Y`.

## 3. Cấu trúc chương mục chuẩn
1. **Khối thông tin đầu bài**: Tên môn học, tên bài Lab, Họ và tên, MSSV, Lớp/Nhóm/Tổ thực hành, Ngày nộp.
2. **Mục tiêu bài thực hành** (3–4 gạch đầu dòng ngắn gọn, bám đúng yêu cầu đề Lab).
3. **Môi trường và công cụ thực hiện**: Hệ điều hành, phiên bản trình biên dịch/IDE/CSDL (ví dụ `GCC 13.2`, `Python 3.12`, `SQL Server 2022`, `Cisco Packet Tracer 8.2`).
4. **Nội dung thực hiện từng bài (`Bài 1`, `Bài 2`, ...)**:
   - Tóm tắt yêu cầu & ý tưởng xử lý (2–4 dòng, giải thích cấu trúc dữ liệu/thuật toán chọn dùng).
   - Mã nguồn hoặc tập lệnh chính (định dạng `Consolas 9.5 pt`, thụt lề chuẩn, có chú thích tiếng Việt cho đoạn xử lý quan trọng).
   - Kết quả chạy thử kèm **ảnh chụp màn hình rõ nét** (Terminal/Output/UI) và dòng `Caption` bên dưới (`Hình 1: Kết quả chạy chương trình Bài 1 với bộ dữ liệu kiểm thử`).
   - Bảng bộ dữ liệu kiểm thử (`Input` | `Expected Output` | `Actual Output` | `Trạng thái`) với các bài lập trình có nhiều trường hợp biên.
5. **Nhận xét và rút kinh nghiệm** (ngắn gọn 1 đoạn: lỗi đã gặp khi chạy và cách xử lý, điều rút ra sau buổi thực hành).

## 4. Độ dài gợi ý
- Lab ngắn 1–3 bài: **3–6 trang**.
- Lab đầy đủ nhiều câu + ảnh chụp màn hình: **6–12 trang**.
- Tránh kéo dài bằng cách dán ảnh chụp toàn màn hình Desktop quá lớn hoặc dán nguyên mã nguồn thư viện bên thứ ba.

## 5. Tiêu chí Rubric thường gặp
- **Chạy đúng yêu cầu chức năng & trường hợp biên** (40–50%): Có bằng chứng biên dịch/chạy thật, xử lý được dữ liệu rỗng, số âm, tràn mảng, ký tự đặc biệt.
- **Chất lượng mã nguồn & giải thích ngắn gọn** (20–30%): Đặt tên biến rõ nghĩa, chia hàm hợp lý, giải thích đúng lý do chọn thuật toán.
- **Minh chứng kết quả (ảnh chụp / log output)** (15–20%): Ảnh sắc nét, thấy rõ dòng lệnh chạy hoặc khung nhập xuất, có `Caption` đánh số liên tục.
- **Tuân thủ quy cách nộp bài** (10%): Đúng tên tệp (`MSSV_HoTen_LabX.pdf` hoặc `.docx`), đúng phiếu nộp bài, nộp kèm mã nguồn `.c`/`.py`/`.sql` nếu đề yêu cầu nén `.zip`.

## 6. Các bẫy dễ mất điểm
- **Chép kết quả đầu ra tự gõ tay thay vì chạy thật**: Dễ sai dấu cách, định dạng số thập phân hoặc lộ kết quả không khớp với mã nguồn trong bài. Luôn biên dịch và chạy kiểm chứng mã nguồn trước khi chép vào `.docx`.
- **Dán code thành ảnh chụp mờ hoặc văn bản mất thụt lề (`Times New Roman`)**: Khó đọc và không tìm kiếm được. Luôn dùng `add_code_block` (`Consolas 9.5 pt`, soft break `<w:br/>`, viền mảnh đen).
- **Thiếu test case biên**: Chỉ thử một trường hợp thuận lợi mà bỏ qua trường hợp biên (`n = 0`, chuỗi rỗng, phần tử không tồn tại).
- **Quên điền đủ thông tin nhóm/tổ thực hành trên đầu phiếu**: Giảng viên thực hành rất khó đối chiếu danh sách lớp khi chấm hàng loạt.
- **Xóa nhầm bảng hướng dẫn hoặc khung chấm điểm có sẵn trong phiếu Lab mẫu**: Khi điền phiếu mẫu của GV, giữ nguyên bảng đánh giá để GV ghi điểm.

## 7. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu bài Lab**:
  > *"Bài thực hành này tập trung cài đặt các thao tác xử lý chuỗi ký tự và kiểu dữ liệu cấu trúc (`struct`) trong ngôn ngữ C, đồng thời kiểm thử từng hàm trên các bộ dữ liệu hợp lệ và trường hợp biên."*
- **Giải thích ngắn trước đoạn mã nguồn**:
  > *"Ở Bài 2, chương trình dùng hàm chuẩn hóa khoảng trắng duyệt một lần với hai chỉ số đọc và ghi nhằm giữ độ phức tạp thời gian `O(n)` và không cấp phát thêm mảng phụ."*
- **Nhận xét cuối bài Lab**:
  > *"Toàn bộ 5 bài trong Lab 8 đã biên dịch không có cảnh báo với cờ `-Wall` và vượt qua các bộ kiểm thử đề ra. Trong quá trình làm bài, lỗi đọc sót ký tự xuống dòng sau `scanf` được xử lý bằng cách dọn bộ đệm trước khi gọi `fgets`."*
