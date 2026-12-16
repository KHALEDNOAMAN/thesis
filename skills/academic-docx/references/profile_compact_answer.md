# Profile B — Phiếu trả lời bài thi / bài lab tối giản (Compact Answer Sheet)

Hồ sơ chuẩn hóa từ định dạng bài thi thực hành / bài lab Mạng máy tính (`SV000001.docx`, bài thi mạng mẫu). Thiết kế ưu tiên sự gọn gàng, sạch sẽ, dễ in trắng đen và đọc nhanh khi chấm thi.

---

## 1. Hình học trang & màu sắc

- **Khổ giấy**: A4 dọc (`21.0 cm × 29.7 cm`).
- **Lề trang**:
  - Trên (`top`): `1.05 cm`
  - Dưới (`bottom`): `1.05 cm`
  - Trái (`left`): `1.6 cm`
  - Phải (`right`): `1.6 cm`
  - Bề rộng vùng nội dung hữu ích: **`17.8 cm`** (`21.0 - 1.6 - 1.6`).
- **Header / Footer / Viền trang**: **Không sử dụng** (không đánh số trang, không kẻ khung bìa).
- **Màu sắc**: **100% đơn sắc đen trắng (`#000000`)**. Tuyệt đối **không tô nền** (`w:shd`) cho tiêu đề, ô tiêu đề bảng hay khung mã lệnh CLI.

---

## 2. Dòng thông tin sinh viên & phân cấp tiêu đề

- **Dòng đầu tiên của trang 1** (căn trái, `space_before = 0 pt`, `space_after = 4 pt`, `Times New Roman 12 pt`):
  - Mẫu chuẩn: `**Họ và tên:** NGUYỄN VĂN A — **MSSV:** SV000001` (nhãn in đậm, giá trị thường; dấu `—` chỉ giữ đúng trên dòng tiêu đề thông tin sinh viên này theo mẫu `SV000001.docx`, không dùng trong đoạn văn).
  - Cập nhật `core_properties.author` sạch (ví dụ `Nguyen Van A`).
- **Tiêu đề câu hỏi**: Căn trái, in đậm, `Times New Roman 12 pt`, `keep_with_next = True`:
  - Ví dụ: `Câu 1 (3 điểm): Chia mạng con FLSM và lập bảng địa chỉ`
- **Ý nhỏ**: Ký hiệu `a)`, `b)`, `c)` (**không** thêm dấu chấm sau ngoặc đóng), in đậm khi là tiêu đề tiểu mục.
- **Danh sách gạch đầu dòng 2 cấp**:
  - Cấp 1: dấu tròn `•`
  - Cấp 2: gạch ngang ngắn `–` (hoặc `-`) thụt lề gọn, tránh thụt quá sâu làm hẹp dòng.

---

## 3. Hệ thống kiểu chữ (Typography)

| Thành phần | Font (đủ 4 thuộc tính `ascii/hAnsi/cs/eastAsia`) | Cỡ chữ | Giãn dòng | Khoảng cách đoạn |
| --- | --- | --- | --- | --- |
| Văn bản thân bài | `Times New Roman` | `12 pt` | `1.1` | `after = 1.5–4 pt` |
| Công thức toán học | Word Equation OMML (`Cambria Math`) | `12 pt` | Theo dòng | Biến in nghiêng, số/toán tử thẳng (`<m:nor/>`), mũ/chỉ số dùng `<m:sSup>`/`<m:sSub>` |
| Bảng dữ liệu | `Times New Roman` | `11 pt` | `1.1` | `before = 0 pt`, `after = 0 pt` |
| Lệnh cấu hình CLI / Code | `Consolas` | `9.5 pt` | `1.08` | Ngắt dòng trong ô bằng soft line break (`<w:br/>`) |
| Chú thích hình (`Caption`) | `Times New Roman` | `11 pt` | `1.1` | Căn giữa, `before = 2 pt`, `after = 4 pt`, nhãn **`Hình X.Y:`** in đậm |

---

## 4. Quy chuẩn bảng biểu & khung chèn ảnh

### 4.1. Bảng dữ liệu (`Subnet Table`, `Address Table`, bảng tóm tắt)
- Viền bảng: nét liền (`single`), màu đen `#000000`, độ dày `0.5 pt` (`w:sz="4"`).
- Bố cục cố định (`tblLayout = fixed`) với tổng bề rộng đúng **`17.8 cm`**.
- Hàng tiêu đề: đặt `<w:tblHeader/>` để tự lặp lại khi sang trang, chữ in đậm, căn giữa, không tô nền.
- Chống rách hàng: đặt `<w:cantSplit/>` cho **mọi** hàng; căn giữa theo chiều dọc (`vAlign = center`).
- Lề trong ô (`tblCellMar`): `top/bottom = 45–55 dxa`, `left/right = 70 dxa`.
- Các dòng mạng con dự phòng (`Dự phòng` / `Mạng 8`…`Mạng 16`): định dạng **in nghiêng toàn bộ các ô trong dòng** để phân biệt trực quan mà không cần tô màu nền.

### 4.2. Bảng lệnh cấu hình CLI 2 cột
- Cấu trúc 2 cột bằng nhau: mỗi cột rộng **`8.9 cm`** (tổng `17.8 cm`).
- Viền nét liền đen `0.5 pt`, không tô nền.
- Hàng đầu tiên là tên thiết bị in đậm, căn giữa (ví dụ `Router A` | `Router B`, hoặc `Router 1` | `Router 2`).
- Hàng nội dung đặt lệnh CLI bằng `Consolas 9.5 pt`, giãn dòng `1.08`, mỗi lệnh ngăn cách bằng `<w:br/>` trong cùng đoạn để tránh khoảng trắng thừa giữa các dòng lệnh.

### 4.3. Khung chèn ảnh chụp màn hình (Screenshot Frame)
- Dựng bằng bảng `1 × 1` có bề rộng **`17.8 cm`**, viền **nét đứt** (`val="dashed"`), màu đen `#000000`, độ dày `0.5 pt` (`sz="4"`).
- Chiều cao tối thiểu của hàng (`trHeight`, rule `atLeast`):
  - **`~5.5 cm`** cho sơ đồ mạng tổng thể (Topology).
  - **`~4.5 cm`** cho cửa sổ cấu hình CLI, cấu hình IP trên PC hoặc kết quả kiểm tra `ping`.
- Nội dung khi chưa có ảnh: dòng chữ căn giữa (ngang và dọc), in nghiêng: `[ Chèn ảnh chụp màn hình vào đây ]`.
- Khi đã có ảnh thật: chèn ảnh với bề rộng khoảng **`17.45 cm`** (chừa mép trong khung) và đặt dòng chú thích **`Hình X.Y:`** ngay dưới bảng.

---

## 5. Lưu ý riêng từ người dùng (Bắt buộc tuân thủ)

Các quy tắc sau được đúc kết trực tiếp từ bài thi mạng mẫu:

1. **Súc tích, đi thẳng trọng tâm**: Không viết rào đón dài dòng; bám sát nhịp gọn gàng của bản hoàn thiện `SV000001.docx`.
2. **Không nhồi cột `Phân bổ sử dụng` vào Subnet Table**:
   - Giữ bảng `Subnet Table` đúng **5 cột** gọn thoáng:
     1. `STT`
     2. `Địa chỉ mạng (Network/CIDR)`
     3. `Subnet Mask`
     4. `Dải IP khả dụng (Usable Host Range)`
     5. `Địa chỉ Broadcast`
   - Đặt phần phân bổ mạng con **ngay bên dưới bảng** dạng danh sách rõ ràng:
     - `Mạng 1: ...`
     - `Mạng 2: ...`
     - `Mạng 8 – Mạng 16: dự phòng mở rộng`
3. **Không mở đầu kiểu `"Từ sơ đồ mạng ban đầu..."`**:
   - Nêu thẳng địa chỉ mạng gốc, **đúng lớp địa chỉ IP** và Default Subnet Mask.
   - Ví dụ chuẩn: `Địa chỉ mạng ban đầu 10.0.0.0/8 là địa chỉ mạng lớp A có Default Subnet Mask 255.0.0.0...`
   - Luôn kiểm chứng kỹ lớp mạng trước khi viết: `10.0.0.0/8` là **lớp A**, `172.16.0.0/16` là **lớp B**, `192.168.x.0/24` là **lớp C**.
4. **Bỏ đoạn rào đón `"Quy ước gán địa chỉ:"` thừa thãi**: Vào thẳng bảng `Address Table` trừ khi đề bài yêu cầu giải thích rõ quy ước gán IP.
5. **Tham khảo code thực tế**: Xem mã nguồn mẫu tại [../scripts/examples/compact_answer_example.py](../scripts/examples/compact_answer_example.py) và dùng [../scripts/inspect_docx.py](../scripts/inspect_docx.py) khi cần soi thông số từ một tệp `.docx` có sẵn.
