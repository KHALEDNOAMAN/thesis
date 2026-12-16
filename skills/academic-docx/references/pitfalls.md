# Các bẫy kỹ thuật thường gặp & cách phòng tránh (Technical Pitfalls)

Tổng hợp toàn bộ sự cố kỹ thuật thực tế đã gặp khi dựng `.docx` OMML, xuất PDF qua Word COM và chạy lệnh trên Windows PowerShell 5.1.

---

## 1. Bẫy OMML (`omml_builder.py`)

### 1.1. `m_delim([a, b], "[", "]")` tự chèn dấu gạch dọc `|`
- **Nguyên nhân**: Trong hàm `m_delim(parts, beg, end, sep)`, mỗi phần tử cấp 1 của `parts` được gói thành một thẻ `<m:e>` riêng. Khi `<m:d>` có từ 2 thẻ `<m:e>` trở lên mà không chỉ định `sep`, Word mặc định vẽ dấu phân cách `|` ở giữa.
- **Cách đúng**: Nếu muốn nhiều thành phần nằm trong **cùng một cặp ngoặc đơn/ngoặc vuông**, luôn bọc ngoặc kép lồng 2 lớp:
  ```python
  # ĐÚNG: 1 slot <m:e> chứa cả a và b
  m_delim([[a, m_t(", "), b]], beg="[", end="]")

  # SAI: tạo 2 slot <m:e> -> Word tự chèn dấu phân cách giữa a và b
  m_delim([a, b], beg="[", end="]")
  ```
- Chỉ truyền danh sách nhiều phần tử cấp 1 khi thật sự muốn vách ngăn (ví dụ ma trận mở rộng `m_aug` dùng `sep="|"`).

### 1.2. Thẻ `<m:e>` rỗng trong `<m:sSup>` / `<m:sSub>`
- **Nguyên nhân**: Gọi `m_sup("", "T")` hoặc truyền chuỗi/list rỗng làm cơ số khiến Word hiển thị ô vuông nét đứt lỗi công thức hoặc hỏng XML.
- **Cách đúng**: Luôn truyền cơ số không rỗng (ví dụ `m_sup(m_v("A"), m_t("T"))` hoặc `m_sup(m_delim([...]), m_t("−1"))`).

---

## 2. Bẫy Windows PowerShell 5.1

1. **Không dùng `&&` hay `||`**: Luôn nối lệnh bằng `;` (và kiểm tra `$LASTEXITCODE` nếu cần).
2. **PowerShell 5.1 làm mất `\"` trong `python -c "..."`**:
   - Tránh viết mã Python có nhiều dấu ngoặc kép thoát `\"` trong `python -c "..."`.
   - **Cách đúng**: Truyền code qua here-string single-quote rồi pipe vào Python, hoặc lưu ra tệp `.py`:
     ```powershell
     @'
     import json
     print(json.dumps({"ok": True}))
     '@ | python -
     ```
3. **Chạy script xuất PDF có log theo thời gian thực**: Thêm cờ `python -u` để log không bị đệm khi Word COM xử lý lâu.

---

## 3. Bẫy Microsoft Word COM & tệp khóa

1. **Word COM bị treo hoặc giữ tiến trình ngầm**:
   - Đóng các tiến trình `WINWORD` dư thừa trước khi chạy batch xuất PDF (`Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force` — chỉ dùng khi chắc chắn người dùng không mở tài liệu chưa lưu, hoặc cảnh báo trước).
   - Xuất **từng tệp một** qua `scripts/export_pdf.py`, đặt timeout rõ ràng (~120 giây) để tránh treo vô hạn.
   - Sau khi xuất xong, kiểm tra và dọn các tệp khóa tạm `~$*.docx` nếu còn sót.
2. **Tệp `.docx` đích đang mở trong cửa sổ Microsoft Word của người dùng**:
   - `doc.save(path)` hoặc `os.replace(...)` sẽ báo `PermissionError`.
   - **Cách xử lý**: Lưu sang tệp mới có hậu tố `_Updated.docx` (ví dụ `SV000001_Updated.docx`) và thông báo rõ cho người dùng đóng bản cũ trước khi đổi tên.

---

## 4. Bẫy đóng gói lại ZIP `.docx` (`zipfile`)

- Khi viết hàm chỉnh sửa XML bên trong `.docx` (ZIP archive):
  - **SAI**: `zout.writestr(item, data)` với `item` là đối tượng `ZipInfo` đọc từ `zin.infolist()`. Khi độ dài `data` thay đổi, một số phiên bản/trình đọc có thể gặp sai lệch kích thước hoặc cờ nén của `ZipInfo` cũ.
  - **ĐÚNG**: Luôn truyền chuỗi tên tệp `zout.writestr(item.filename, data)` (đã áp dụng trong `sanitize_docx_package`).

---

## 5. Bẫy font CJK fallback (`YuGothic-Regular`)

- **Hiện tượng**: PDF xuất từ Word bất ngờ nhúng `YuGothic-Regular` (thường ở trang `ABBREVIATIONS` hoặc chỗ chứa dấu nháy cong `’`).
- **Nguyên nhân**: Run mang `w:ascii="Times New Roman"` nhưng thiếu `w:eastAsia="Times New Roman"`, đồng thời `styles.xml` / `theme1.xml` / `fontTable.xml` của template vẫn còn khai báo font Nhật (`Yu Gothic`, `MS Mincho`).
- **Cách phòng tránh**:
  - Gọi `set_rfonts_all(run, "Times New Roman")` cho mọi run text.
  - Chạy `sanitize_docx_package(...)` trước và sau Word COM save.
  - Xác nhận bằng `scripts/audit_pdfs.py` (tự động báo cảnh báo nếu phát hiện bất kỳ font CJK nào trong PDF).

---

## 6. Bẫy bảng biểu bị xẻ dòng cuối sang trang sau

- **Hiện tượng**: Dù đã gọi `prevent_table_row_splits(table)` (`<w:cantSplit/>`), hàng cuối cùng của bảng (ví dụ dòng 2 của `Table 1.3`) vẫn rơi lẻ loi sang đầu trang kế tiếp.
- **Nguyên nhân**: `<w:cantSplit/>` chỉ ngăn **bản thân một hàng** bị cắt đôi, không buộc các hàng đi cùng nhau.
- **Cách phòng tránh**: Ngoài `<w:cantSplit/>`, đặt `p.paragraph_format.keep_with_next = True` cho toàn bộ đoạn văn trong mọi hàng trừ hàng cuối cùng (`for row in table.rows[:-1]: ...`). Nếu bảng quá dài (nhiều trang, như Subnet Table 16 dòng ở Profile B), chỉ đặt `keep_with_next = True` cho hàng tiêu đề + `<w:tblHeader/>` để lặp tiêu đề tự nhiên.

---

## 7. Bẫy đặc thù của `Template_VN.dotx`

1. Phải chuyển content-type từ `template.main+xml` sang `document.main+xml` mới mở được bằng `python-docx`.
2. Đoạn nội dung `TÓM TẮT` có sẵn `<w:ind w:left="720"/>` làm lệch toàn khối sang phải → phải gỡ `w:ind` cũ và đặt `left="0", right="0", firstLine="720"`, `jc="both"`.
3. Phía trên `TÓM TẮT` có sẵn một đoạn `TÊN ĐỀ TÀI` dư thừa → cần xóa bỏ.
4. Trang `LỜI CAM ĐOAN` có nhiều đoạn trống thừa đẩy chữ ký sang trang mới → cần xóa đoạn trống dư để chữ ký 2 sinh viên nằm gọn trang `ii`.

---

## 8. Bẫy môi trường Python & kiểm chứng hình ảnh

1. **Thư viện không có sẵn trên máy**: `sympy` và `pytest` **không được cài** trong môi trường Python mặc định.
   - Dùng `numpy` + `fractions` cho tính toán đại số chính xác và `python -m unittest` cho kiểm thử tự động.
2. **Cập nhật assertion khi số trang thay đổi**: Sau khi chỉnh bố cục làm tăng/giảm số trang PDF, nhớ cập nhật lại số trang kỳ vọng trong các script kiểm thử tự động nếu có.
3. **Không đọc hình đề bài bằng extract text**: Mọi sơ đồ mạch điện (cực `+`/`-`, chiều mũi tên), đồ thị giao thông, sơ đồ mạng (tên cổng `Fa0/0`, `S0/0/0`) bắt buộc xuất PNG qua `fitz` (`dpi >= 150`) và kiểm tra trực tiếp bằng `read_file`.
