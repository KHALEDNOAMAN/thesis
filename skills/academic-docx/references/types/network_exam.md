# Bài thi & Bài lab Mạng máy tính (`network_exam`)

## 1. Khi nào dùng
- Dùng cho bài thi thực hành cuối kỳ, bài kiểm tra giữa kỳ hoặc bài tập lớn môn **Nhập môn Mạng máy tính / Mạng máy tính / Thực hành CCNA** (ví dụ `Final Test - N8T2.pdf`, `SV000001.docx`, `Bai_Lam_Mang_May_Tinh_FLSM_EIGRP.docx`).
- Bao gồm các nhóm bài: chia địa chỉ IPv4 **FLSM / VLSM**, lập **Subnet Table** & **Address Table**, định tuyến tĩnh và động (**RIPv2**, **EIGRP**, **OSPF**), **VLAN / Trunking / Inter-VLAN (Router-on-a-Stick)**, **Standard / Extended ACL**, **NAT / PAT / DHCP**, và minh chứng mô phỏng **Cisco Packet Tracer**.

## 2. Profile định dạng khuyến nghị
- **Profile B** ([../profile_compact_answer.md](../profile_compact_answer.md)) theo đúng mẫu đã hoàn thiện `SV000001.docx`:
  - A4 dọc (`21.0 × 29.7 cm`), lề trên/dưới `1.05 cm`, trái/phải `1.60 cm` (vùng nội dung `17.80 cm`), không Header/Footer.
  - Đơn sắc `#000000`, **không tô nền** cho bảng hay khung CLI.
  - Dòng đầu: `**Họ và tên:** <HỌ TÊN> — **MSSV:** <MSSV>`.
  - Công thức tính bit mượn/host dùng OMML `Cambria Math 12 pt`; bảng dữ liệu `Times New Roman 11 pt` viền đen `0.5 pt`; lệnh CLI đặt trong bảng 2 cột (`8.9 cm` mỗi cột) bằng `Consolas 9.5 pt` có `<w:br/>`; khung ảnh Packet Tracer là bảng `1 × 1` rộng `17.8 cm` viền **nét đứt `0.5 pt`**.

## 3. Cấu trúc chương mục chuẩn
1. **Dòng thông tin sinh viên** (dòng 1 trang 1).
2. **Câu 1 (X điểm): Thiết kế sơ đồ địa chỉ mạng (`FLSM` hoặc `VLSM`)**:
   - `a)` Phân tích yêu cầu số mạng con, số host (kể cả tỷ lệ dự phòng tăng trưởng nếu đề yêu cầu) và xác định đúng **lớp mạng IP** + Default Subnet Mask.
   - `b)` Tính toán tham số chia mạng con (số bit mượn `n`, prefix mới `/p`, Subnet Mask, bước nhảy block size, số host khả dụng `2^h - 2`, kiểm chứng bằng Python `ipaddress`).
   - `c)` **Bảng chia mạng con (`Subnet Table`)**: Giữ đúng **5 cột** gọn thoáng (`STT`, `Địa chỉ mạng (Network/CIDR)`, `Subnet Mask`, `Dải IP khả dụng (Usable Host Range)`, `Địa chỉ Broadcast`); dòng dự phòng in nghiêng toàn hàng.
   - **Phân bổ sử dụng đặt ngay dưới bảng** dạng danh sách: `Mạng 1: ...`, `Mạng 2: ...`, `Mạng 8 – Mạng 16: dự phòng mở rộng`.
   - `d)` **Bảng gán địa chỉ (`Address Table`)**: Vào thẳng bảng (`Thiết bị`, `Cổng (Interface)`, `Địa chỉ IP`, `Subnet Mask`, `Default Gateway`), không viết đoạn rào đón `"Quy ước gán địa chỉ:"` thừa trừ khi đề yêu cầu.
3. **Câu 2 (X điểm): Thiết kế sơ đồ mạng và cấu hình thiết bị**:
   - Khung ảnh sơ đồ Topology (`1 × 1`, nét đứt `0.5 pt`, cao `~5.5 cm`, `Caption` `Hình 2.1: ...`).
   - Bảng lệnh CLI 2 cột (`Router A` | `Router B`, hoặc `Switch` | `Router`) định dạng `Consolas 9.5 pt` cho từng khối: đặt tên/bảo mật cơ bản, gán IP cổng (`no shutdown`, `clock rate` nếu có đầu DCE), định tuyến (`RIPv2` với `version 2` và `no auto-summary`, hoặc `EIGRP` / `OSPF` đúng wildcard mask), cấu hình **VLAN/Trunking/Subinterface** (`encapsulation dot1Q`), **ACL** (gắn đúng chiều `in`/`out` và đúng cổng gần nguồn/đích), **NAT/DHCP**.
4. **Câu 3 (X điểm): Kiểm tra kết nối và xác minh hoạt động**:
   - Khung ảnh nét đứt (`~4.5 cm`) + `Caption` cho bảng định tuyến (`show ip route`), cấu hình giao diện (`show ip interface brief`), cấu hình IP trên PC và kết quả kiểm tra `ping` / `tracert` thông suốt (hoặc bị chặn đúng kịch bản ACL).

## 4. Độ dài gợi ý
- Bài thi thực hành 2–3 câu (gồm bảng Subnet, Address, CLI và 3–5 khung ảnh): **4–8 trang**.

## 5. Tiêu chí Rubric thường gặp
- **Tính đúng địa chỉ mạng, Mask, dải Host, Broadcast** (30–40%): Không sai phép cộng bước nhảy, không chồng lấn dải IP.
- **Bảng Address Table khớp sơ đồ & quy ước đề** (15–20%): Đúng tên cổng (`G0/0`, `Fa0/0`, `S0/0/0`), đúng Default Gateway trên từng PC.
- **Lệnh CLI chính xác cú pháp Cisco IOS** (25–30%): Không quên `no shutdown`, `version 2` + `no auto-summary` (RIPv2), đúng `wildcard mask` (EIGRP/OSPF/ACL), đúng `area 0` (OSPF), đúng thứ tự câu lệnh `ACL` trước câu lệnh ẩn `deny any`.
- **Minh chứng Packet Tracer & kiểm tra thông mạng** (15–20%): Đủ ảnh Topology, `show ip route`, `ping` thành công giữa các mạng khác VLAN/Router.

## 6. Các bẫy dễ mất điểm
- **Nhầm lớp mạng gốc**: Viết nhầm `10.0.0.0/8` thành lớp B hay `172.16.0.0/16` thành lớp C. Luôn kiểm tra dải octet đầu (`1–126` lớp A `/8`, `128–191` lớp B `/16`, `192–223` lớp C `/24`).
- **Mở đầu sáo rỗng kiểu `"Từ sơ đồ mạng ban đầu..."`**: Đi thẳng vào khai báo địa chỉ mạng gốc, lớp địa chỉ và Default Subnet Mask theo lưu ý riêng của người dùng.
- **Nhồi cột `Phân bổ sử dụng` vào `Subnet Table`**: Làm các cột IP bị xuống dòng xấu. Luôn tách danh sách phân bổ đặt ngay bên dưới bảng 5 cột.
- **VLSM không sắp xếp giảm dần theo số host**: Chia subnet nhỏ trước sẽ gây phân mảnh và chồng lấn dải IP. Luôn sắp xếp mạng cần nhiều host nhất trước, mạng WAN `/30` xếp cuối.
- **Quên `clock rate` hoặc sai chiều ACL**: Standard ACL đặt gần **đích**, Extended ACL đặt gần **nguồn**; quên câu lệnh `permit ip any any` ở cuối ACL chặn một host sẽ chặn sạch toàn bộ lưu lượng còn lại.
- **Không kiểm tra bằng Python `ipaddress`**: Luôn viết script ngắn kiểm tra mọi subnet, mask, host đầu/cuối, broadcast và wildcard mask trước khi xuất `.docx`.

## 7. Câu mở / câu chuyển / câu kết mẫu đúng giọng sinh viên
- **Mở đầu phần phân tích địa chỉ mạng (đúng lưu ý người dùng)**:
  > *"Địa chỉ mạng ban đầu `10.0.0.0/8` là địa chỉ mạng lớp A có Default Subnet Mask `255.0.0.0`. Với yêu cầu 4 mạng hiện tại và dự phòng tăng trưởng 100%, tổng số mạng con cần chia tối thiểu là 8 mạng con."*
- **Dẫn từ bảng Subnet sang phân bổ bên dưới**:
  > *"Phân bổ các mạng con từ Bảng 1 cho từng phân đoạn mạng như sau:"*
- **Chuyển sang phần kiểm tra kết nối**:
  > *"Sau khi hoàn tất cấu hình giao diện và định tuyến RIPv2 trên hai Router, tiến hành kiểm tra bảng định tuyến bằng lệnh `show ip route` và chạy `ping` từ các máy trạm thuộc từng LAN đến nhau để xác nhận thông mạng."*
