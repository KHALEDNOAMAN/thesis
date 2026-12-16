# Profile A — Báo cáo/tiểu luận chính thức theo mẫu của khoa/trường

Hồ sơ chuẩn hóa từ mẫu báo cáo học thuật chính thức (`SV000002_SV000001_VN.docx/.pdf` và `SV000002_SV000001.docx/.pdf`), bám chặt cấu trúc quy chuẩn của mẫu báo cáo khoa/trường.

---

## 1. Quy tắc bắt buộc về mẫu báo cáo của đơn vị đào tạo (Template)

- **Tuyệt đối không dựng tay từ trang trắng** khi đề yêu cầu dùng mẫu báo cáo chính thức của khoa/trường (sai mẫu có thể bị trừ điểm nặng hoặc 0 điểm toàn bài).
- **Bản tiếng Việt**: Clone từ tệp mẫu `.dotx` của khoa (ví dụ `Template_VN.dotx`) bằng cách chuyển đổi content-type trong `[Content_Types].xml`:
  - Thay `application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml` thành `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml` (xem hàm `convert_dotx_to_docx` trong [../scripts/examples/formal_report_vn/build_final_report_vn.py](../scripts/examples/formal_report_vn/build_final_report_vn.py)).
- **Bản tiếng Anh**: Clone trực tiếp từ `Template_EN.docx`.
- Giữ nguyên toàn bộ khung trang bìa, khung viền bìa, cấu trúc `Section` (đánh số trang La Mã `i, ii, iii...` ở phần đầu và Ả Rập `1, 2, 3...` ở phần nội dung chính) và hệ thống `Style` (`Heading 1`, `Heading 2`, `Caption`, `TableofFigures`) của mẫu Khoa.

---

## 2. Trang bìa ngoài & trang bìa trong

- **Tiêu đề loại báo cáo**: `BÁO CÁO CUỐI KỲ` (VN) hoặc `FINAL REPORT` (EN) kèm đúng tên môn học và mã học phần (ví dụ `ĐẠI SỐ TUYẾN TÍNH CHO CÔNG NGHỆ THÔNG TIN (501032)`).
- **Danh sách sinh viên**: Ghi hoa đầy đủ họ tên và MSSV theo đúng thứ tự nhóm:
  - Ví dụ nhóm 2 SV: `TRẦN THỊ B - SV000002` và `NGUYỄN VĂN A - SV000001`.
- **Học vị giảng viên hướng dẫn**:
  - Bản tiếng Việt: **`ThS.`** (ví dụ `ThS. Nguyễn Văn C`).
  - Bản tiếng Anh: **`MIT.`** (Master of Information Technology — kiểm tra kỹ, không để sót `MSc.` hay placeholder mẫu).
- Rà sạch toàn bộ chuỗi placeholder cũ của mẫu (`Tiêu đề`, `TÊN ĐỀ TÀI`, `Họ và tên sinh viên`, năm học cũ).

---

## 3. Các trang phần đầu (Đánh số La Mã `i, ii, iii...`)

1. **`LỜI CẢM ƠN` / `ACKNOWLEDGEMENT` (trang `i`)**:
   - Văn phong sinh viên chân thành, gọn gàng, tránh lời hoa mỹ kiểu AI.
   - Chuẩn hóa lề bằng `normalize_front_body_para(p_el, first_line_twips=720)`: `left = 0`, `right = 0`, `firstLine = 720 twips` (`1.27 cm`), căn đều 2 biên (`both`).
2. **`LỜI CAM ĐOAN` / `DECLARATION` (trang `ii`)**:
   - Xóa các đoạn trống thừa có sẵn trong `Template_VN.dotx` để dòng địa điểm/ngày tháng và **cả 2 chữ ký sinh viên** nằm gọn trên đúng trang `ii`, tuyệt đối không bị tràn chữ ký sang trang mồ côi.
3. **`TÓM TẮT` / `ABSTRACT` (trang `iii`)**:
   - **Sửa lỗi lệch lề đặc thù của `Template_VN.dotx`**: Mẫu gốc gán `<w:ind w:left="720"/>` làm toàn bộ đoạn tóm tắt bị đẩy lệch sang phải; phải xóa thuộc tính `w:ind` cũ và đặt lại `left=0, right=0, firstLine=720`, căn đều `both`.
   - **Xóa dòng tiêu đề `TÊN ĐỀ TÀI` thừa** nằm phía trên chữ `TÓM TẮT` trong mẫu gốc.
4. **`MỤC LỤC` / `TABLE OF CONTENTS`**:
   - Dùng trường `TOC` động của Word để Word COM tự cập nhật số trang chính xác qua 2 lượt `Repaginate`.
5. **`DANH MỤC HÌNH VẼ` / `LIST OF FIGURES`** và **`DANH MỤC BẢNG BIỂU` / `LIST OF TABLES`**:
   - Tiêu đề tạo bằng `make_unnumbered_heading1(...)` trong [../scripts/omml_builder.py](../scripts/omml_builder.py) (`Heading1` với `numId=0`, căn giữa, có ngắt trang trước) để vào Mục lục bậc 1 mà không bị đánh số chương.
   - Nội dung danh mục tạo bằng `make_tof_field_para("Hình")` / `make_tof_field_para("Bảng")` (VN) hoặc `"Figure"` / `"Table"` (EN) → sinh trường `TOC \h \z \c "<label>"`.
6. **`DANH MỤC CHỮ VIẾT TẮT` / `ABBREVIATIONS`**:
   - Tiêu đề `make_unnumbered_heading1(...)` + bảng 2 cột không viền (`set_table_borderless`), dùng `Times New Roman 13 pt` và gán đủ `w:eastAsia="Times New Roman"` cho mọi run.

---

## 4. Phần nội dung chính (Đánh số Ả Rập `1, 2, 3...`)

- **Ngắt section**: Giữ nguyên `sectPr` chuyển đổi số trang La Mã → Ả Rập ngay trước Chương 1.
- **Đặt tên Chương 1 (`Heading 1`)**:
  - Khi đề bài quy định rõ cấu trúc (ví dụ `Chapter 1: Solutions`), **giữ đúng đánh số `CHƯƠNG 1. LỜI GIẢI`** (hoặc `CHAPTER 1. SOLUTIONS`), không tự ý bỏ chữ `CHƯƠNG 1` chỉ vì báo cáo có 1 chương — trừ khi thông báo của giảng viên nói rõ không đánh số chương.
- **Tiêu đề bài tập (`Heading 2`)**: `1.1 Bài 1: ...` → `1.10 Bài 10: ...` (hoặc `1.1 Exercise 1: ...`).
- **Định dạng thân bài**:
  - `Times New Roman 13 pt`, giãn dòng `1.3`, `space_after = 5 pt`, căn đều 2 biên (`JUSTIFY`), `first_line_indent = 0` trong các bước giải.
  - Mọi công thức toán học dựng bằng **Word Equation OMML thật** (`Cambria Math`) thông qua `add_body_para` (`('m', ...)`) và `add_math_para` trong [../scripts/omml_builder.py](../scripts/omml_builder.py).
  - Kết thúc bài dùng `add_plain_conclusion` (đoạn văn tự nhiên, không hộp callout tô màu lặp 10/10 bài).
- **Chú thích Hình & Bảng (`Caption`)**:
  - Luôn tạo qua `add_caption(doc, label, description)` (`STYLEREF 1` + `SEQ Hình` / `SEQ Bảng` hoặc `Figure` / `Table`) để Danh mục hình/bảng tự động thu thập đủ và đúng số trang.
  - Chú thích **Bảng** đặt **phía trên** bảng (`keep_with_next = True`); chú thích **Hình** đặt **phía dưới** hình (đoạn chứa hình đặt `keep_with_next = True`).
- **Bảng biểu chống rách dòng**:
  - Dùng `set_table_borders` + `prevent_table_row_splits` (`<w:cantSplit/>`).
  - **Bắt buộc**: Đặt `paragraph_format.keep_with_next = True` cho mọi đoạn trong các hàng không phải hàng cuối (`table.rows[:-1]`) để ngăn tình trạng dòng cuối của bảng bị xẻ rơi sang trang sau một mình.

---

## 5. Tài liệu tham khảo (`TÀI LIỆU THAM KHẢO` / `REFERENCES`)

- Tạo tiêu đề bằng `make_unnumbered_heading1("TÀI LIỆU THAM KHẢO", page_break_before=True)`.
- Định dạng chuẩn **APA 7th edition** (thụt lề treo `hanging indent`, sắp xếp theo họ tác giả).
- Bản tiếng Việt tách rõ 2 nhóm con: **`Tiếng Việt`** và **`Tiếng Anh`**.
- **Quy tắc sống còn**: Chỉ ghi nguồn thật, đã xác minh tên tác giả, năm, ấn bản, nhà xuất bản. **Tuyệt đối không bịa tài liệu tham khảo** và không gán quy ước toán học cụ thể vào một đầu sách nếu chưa tự kiểm chứng.
- **Bộ nguồn đã xác minh dùng lại được cho môn Đại số tuyến tính**:
  - *Tiếng Việt*:
    - Đỗ Công Khanh (Chủ biên), Ngô Thu Lương, & Nguyễn Minh Hằng. (2010). *Đại số tuyến tính*. NXB Đại học Quốc gia TP. Hồ Chí Minh.
    - Nguyễn Hữu Việt Hưng. (2000). *Đại số tuyến tính*. NXB Đại học Quốc gia Hà Nội.
  - *Tiếng Anh*:
    - Anton, H., & Rorres, C. (2014). *Elementary Linear Algebra: Applications Version* (11th ed.). John Wiley & Sons.
    - Larson, R. (2017). *Elementary Linear Algebra* (8th ed.). Cengage Learning.
    - Lay, D. C., Lay, S. R., & McDonald, J. J. (2021). *Linear Algebra and Its Applications* (6th ed.). Pearson.
    - Strang, G. (2016). *Introduction to Linear Algebra* (5th ed.). Wellesley-Cambridge Press.

---

## 6. Mã nguồn tham khảo thực tế

Xem bộ script hoàn chỉnh đã kiểm chứng tại [../scripts/examples/formal_report_vn/](../scripts/examples/formal_report_vn/) (`build_final_report_vn.py`, `vn_exercises_part1.py`, `vn_exercises_part2.py`).
