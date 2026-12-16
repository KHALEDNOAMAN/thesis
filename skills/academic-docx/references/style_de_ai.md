# Quy chuẩn viết học thuật tự nhiên, xóa vết AI & vệ sinh pháp y DOCX/PDF

Tài liệu đúc kết từ quá trình kiểm định thực tế bằng công cụ kiểm định đạo văn/AI nội bộ trên báo cáo cuối kỳ Khoa CNTT TDTU — đưa điểm nghi vấn AI của bản nộp xuống mức **rất thấp** (`Overall AI = 12.8`, `Prose-Only AI = 14.28`, `PDF Forensic = 6.0` trên bản VN và `13.0` trên bản EN — thấp hơn cả bài mẫu sinh viên năm 2025 ở mức `16.9`).

---

## 1. Ngưỡng kiểm định mục tiêu

- **`Overall AI`**: `< 22` (mức `low`)
- **`Prose-Only AI`**: `< 25`
- **`PDF Forensic`**: `<= 10` (mục tiêu `<= 6`)
- **Đạo văn thuần**: thấp sau khi loại khung tiêu đề/mẫu Khoa (whitelist template).

---

## 2. Dấu câu & ký hiệu toán học

1. **Không dùng dấu em-dash (`—`) và en-dash (`–`) trong văn xuôi học thuật**:
   - Thay bằng dấu phẩy, dấu chấm, dấu ngoặc đơn hoặc dấu hai chấm.
   - *(Ngoại lệ duy nhất: dòng tiêu đề sinh viên `Họ và tên: ... — MSSV: ...` ở Profile B nếu người dùng yêu cầu giữ khớp nguyên mẫu `SV000001.docx`.)*
2. **Giữ ký hiệu toán Unicode trong công thức OMML**:
   - Không rải ký hiệu `⟺`, `⇒`, `∈`, `ℝ`, `≠`, `≥`, `←`, `→` trực tiếp thành ký tự trần giữa đoạn văn xuôi.
   - Trong đoạn văn dùng chữ tự nhiên (`suy ra`, `tương đương`, `thuộc`, `khác 0`, `lớn hơn hoặc bằng`) hoặc gói biểu thức gọn trong inline OMML `('m', ...)`.

---

## 3. Danh sách cấm sáo ngữ AI (EN & VI)

### Tiếng Việt — Tuyệt đối tránh
- `đóng vai trò then chốt`, `không thể phủ nhận`, `có thể thấy rõ ràng rằng`, `từ đó ta có thể dễ dàng nhận thấy`
- `một cách toàn diện`, `một cách chi tiết và chặt chẽ`, `tổng kết lại`, `nhìn chung`
- `đáng chú ý là`, `cần lưu ý rằng`, `tối ưu hóa`, `vô cùng quan trọng`, `mang tính nền tảng`
- Lặp dày đặc các từ nối máy móc: `Hơn thế nữa,`, `Bên cạnh đó,`, `Ngoài ra,`, `Do đó,` mở đầu liên tiếp nhiều đoạn.

### Tiếng Anh — Tuyệt đối tránh
- `delve`, `delves`, `tapestry`, `furthermore`, `moreover`, `notably`, `crucially`
- `it is worth noting`, `it is important to note`, `in conclusion`, `comprehensive`, `meticulously`, `seamlessly`
- `robust`, `straightforward`, `plays a pivotal role`, `paramount`, `underscores`, `leveraging`, `pivotal`, `realm`, `nuanced`, `multifaceted`, `intricate`.

---

## 4. Chống khuôn mẫu cấu trúc (Structural De-AI)

1. **Bỏ nhãn khuôn mẫu lặp 10/10 bài**:
   - **Không** dùng khung `Kiến thức nền (...):` hay `Background knowledge (...):` lặp máy móc ở từng bước (hàm `add_bg_note` trong `omml_builder.py` chỉ giữ để tương thích ngược, không nên gọi cho báo cáo mới).
   - Thay vào đó, **lồng tên định lý, định luật, quy tắc, thuật toán bằng chữ in đậm ngay trong câu dẫn tự nhiên**:
     - *Tốt*: `Áp dụng **thuật toán khử Gauss** lên ma trận mở rộng, ta đưa hệ về dạng bậc thang...`
     - *Tốt*: `Theo **Định luật Kirchhoff thứ nhất** về bảo toàn dòng điện tại các nút...`
     - *Tránh*: `**Kiến thức nền (Thuật toán khử Gauss):** Ta sử dụng thuật toán khử Gauss để...`
2. **Không đóng khung callout tô màu cho tất cả kết luận**:
   - Tránh gọi `add_conclusion_box` 10/10 bài (đây là dấu hiệu rất mạnh của báo cáo sinh bằng AI).
   - Dùng `add_plain_conclusion` để viết đoạn kết luận tự nhiên như sinh viên làm bài trên Word.
3. **Đa dạng nhịp câu & cấu trúc giữa các bài**:
   - Không mở đầu mọi bài tập theo cùng một công thức (`Bước 1: ... / Bước 2: ... / Bước 3: ...`).
   - Kết hợp câu ngắn đi thẳng vào phép tính với câu giải thích vừa phải để giữ độ biến thiên độ dài câu (burstiness) tự nhiên.
4. **Không chèn trích dẫn APA kiểu `(Anton & Rorres, 2014)` giữa các bước giải toán**:
   - Đưa trích dẫn chuẩn APA vào riêng mục `TÀI LIỆU THAM KHẢO` cuối báo cáo.
5. **`Lời cảm ơn` mộc mạc, đúng chất sinh viên**:
   - Ngắn gọn 1–2 đoạn, ghi nhận giảng viên hướng dẫn và tinh thần làm việc nhóm, tránh khoa trương.

---

## 5. Vệ sinh Font, OOXML & Metadata PDF (PDF Forensics)

1. **Chặn triệt để fallback font CJK (`YuGothic-Regular`, `MS Gothic`, `MS Mincho`)**:
   - Khi run chữ `Times New Roman` thiếu thuộc tính `w:eastAsia="Times New Roman"`, Microsoft Word trên Windows rất hay fallback dấu nháy cong `’` hoặc ký tự đặc biệt sang `YuGothic-Regular` rồi nhúng thẳng vào PDF.
   - Giải pháp bắt buộc: gọi `set_rfonts_all(run, "Times New Roman")` cho mọi run và để `sanitize_docx_package(...)` quét lại `fontTable.xml`, `styles.xml`, `theme1.xml`, `document.xml`.
2. **Dọn sạch rác kế thừa từ template cũ**:
   - `sanitize_docx_package(...)` trong [../scripts/omml_builder.py](../scripts/omml_builder.py) tự động:
     - Xóa hoàn toàn `docProps/custom.xml` (hay sót `ZOTERO_PREF` từ mẫu cũ) và `customXml/*` (hay sót XML mẫu đề tài cũ như MERN Stack).
     - Gỡ các `Override` và `Relationship` trỏ tới `custom.xml` / `customXml`.
     - Ghi sạch `docProps/core.xml` (`creator`, `lastModifiedBy`, `title`, `subject`, `revision`, `created`, `modified`) và `docProps/app.xml` (`Template = Normal.dotm`, `TotalTime`, `Company`).
3. **Xuất PDF qua Word COM với `IncludeDocProps=True`**:
   - Dùng [../scripts/export_pdf.py](../scripts/export_pdf.py) để đảm bảo `/Author` và `/Title` trong PDF `/Info` khớp tên nhóm sinh viên (PDF trống `/Author` hoặc chứa `Creator = python-docx` / tác giả mẫu cũ sẽ bị điểm pháp y tăng mạnh).
4. **Kiểm định sau cùng**:
   - Chạy [../scripts/audit_pdfs.py](../scripts/audit_pdfs.py) xác nhận danh sách font sạch và `/Author` đúng.
   - Nếu chạy công cụ kiểm định đạo văn/AI nội bộ (nếu có), rà kỹ cả mục `prose` lẫn `pdf_forensics` trước khi bàn giao.
