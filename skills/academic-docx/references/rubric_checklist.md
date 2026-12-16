# Danh mục kiểm tra Rubric, bẫy mất điểm & quy định nộp bài

Tài liệu này gom toàn bộ quy trình đối chiếu rubric và các bẫy mất điểm thực tế đã ghi nhận qua các bài giữa kỳ và cuối kỳ STEM (Đại số tuyến tính, Mạng máy tính).

---

## 1. Quy trình lập bảng ánh xạ Rubric (Bắt buộc trước khi viết)

Trước khi dựng `.docx`, lập bảng ánh xạ 4 cột cho toàn bộ đề bài:

| Câu / Bài | Tiêu chí trong Rubric | Mức điểm | Vị trí đáp ứng trong bài & ghi chú kiểm chứng |
| --- | --- | --- | --- |
| Ví dụ: Bài 4 | Chứng minh độc lập tuyến tính | `0.25` | Tính `det(A) != 0` bằng khai triển Laplace |
| Ví dụ: Bài 4 | Kết luận cơ sở bằng định lý số chiều | `0.25` | Dẫn `dim(R^3) = 3` và Định lý số chiều cơ sở |

### Nguyên tắc chấm điểm cần khắc cốt ghi tâm
- **Luật kiến thức nền (Background knowledge)**: Mỗi bước tính bắt buộc nêu rõ tên định lý, định luật, quy tắc hoặc thuật toán áp dụng (in đậm tự nhiên trong câu dẫn, không lặp nhãn khung máy móc). Tính đúng đáp số nhưng thiếu trích dẫn kiến thức nền có thể mất `0.25` điểm mỗi bài.
- **Cảnh báo `Final answer only`**: Chỉ ghi kết quả cuối mà không có bước biến đổi trung gian chỉ được tối đa mức điểm của tiêu chí đáp số.
- **Kiểm chứng độc lập**: Dù rubric có chính sách `Error carried forward`, luôn chạy script Python (`numpy` / `fractions`) để không sai dấu, sai phân số hay sai bước đầu.

---

## 2. Các bẫy mất điểm kinh điển theo dạng bài

### 2.1. Đại số tuyến tính & Toán ứng dụng

1. **Bẫy Trực chuẩn hóa Gram-Schmidt (Rất dễ bị chặn trần `0.5/1.0`)**:
   - Ngay cả khi các vector đề cho đã trực giao sẵn với nhau (ví dụ `u1 = (4,-8,8)`, `u2 = (8,8,4)`, `u3 = (8,-4,-8)` đều có chuẩn `12` và tích vô hướng từng đôi bằng `0`), **bắt buộc** chạy đủ từng bước Gram-Schmidt và viết tường minh mọi phép tính tích vô hướng (`= 0`) cùng các hình chiếu bằng vector không.
   - Nếu thấy trực giao sẵn rồi đem chia thẳng cho chuẩn để chuẩn hóa sẽ bị trừ nặng (chặn trần `0.5/1.0` điểm).

2. **Bẫy quy ước Ma trận chuyển cơ sở (`Change of Basis`)**:
   - Hai hệ giáo trình dùng chiều định nghĩa ma trận chuyển từ cơ sở `B` sang `B'` ngược nhau (cột là tọa độ vector cơ sở cũ theo mới hoặc ngược lại).
   - **Bắt buộc**: Phát biểu tường minh định nghĩa và công thức ma trận chuyển cơ sở mình chọn ngay đầu câu `(a)`, rồi giữ nhất quán 100% ở câu `(b)` (tính trực tiếp hoặc lấy nghịch đảo và nhân kiểm chứng `P * P^-1 = I`).
   - **Tuyệt đối không** gán quy ước đó cho tên một cuốn giáo trình cụ thể nếu chưa trực tiếp mở sách đối chiếu.

3. **Bẫy khử Gauss & Hệ phương trình tuyến tính**:
   - Viết rõ ma trận mở rộng `[A|b]`.
   - Ghi tường minh từng phép biến đổi sơ cấp theo dòng (`R_2 <- R_2 - 3R_1`, ...).
   - Đưa về dạng bậc thang (`REF`) hoặc bậc thang rút gọn (`RREF`), **so sánh tường minh** `rank(A)` và `rank([A|b])` với số ẩn `n` (Định lý Rouché–Capelli), chỉ rõ số ẩn tự do, đặt tham số và viết nghiệm tổng quát.

4. **Bẫy Mạng lưới giao thông một chiều (Conservation Network)**:
   - Phải lập đủ phương trình cân bằng lưu lượng (`vào = ra`) tại **tất cả các nút** (kể cả khi có 1 phương trình phụ thuộc tuyến tính).
   - Phải nêu rõ ràng điều kiện không âm `f_i >= 0` do đường một chiều, từ đó suy ra miền điều kiện của tham số tự do (ví dụ `t >= 0`).
   - Khi câu hỏi yêu cầu tìm tuyến đường đông nhất: phải **chứng minh bất đẳng thức đúng với mọi giá trị hợp lệ** của tham số tự do (ví dụ với mọi `t >= 0`, `f_3 = t + 60` luôn lớn hơn hoặc bằng mọi `f_i` còn lại).

5. **Bẫy chứng minh Cơ sở trong `R^n`**:
   - Chỉ chứng minh `det(A) != 0` hoặc hạng bằng `n` mới hoàn thành vế **độc lập tuyến tính** (thường chỉ ăn nửa điểm).
   - **Bắt buộc** bổ sung vế kết luận bằng **Định lý số chiều của cơ sở**: trong không gian `R^n` có `dim(R^n) = n`, một tập gồm đúng `n` vector độc lập tuyến tính chắc chắn là một cơ sở (hoặc chứng minh trực tiếp thêm tính sinh).

6. **Bẫy Chéo hóa ma trận (`Diagonalization`)**:
   - Dù đề chỉ ghi `"Tìm ma trận P chéo hóa A"`, vẫn **bắt buộc** trình bày đầy đủ cả `P` và ma trận đường chéo `D` theo **đúng thứ tự cột tương ứng trị riêng**.
   - Giải thích rõ vì sao `A` chéo hóa được và `P` khả nghịch (ví dụ: `A` có `n` trị riêng phân biệt nên `n` vector riêng tương ứng độc lập tuyến tính, do đó `det(P) != 0` và `P^-1 A P = D`).

7. **Bẫy Bình phương tối thiểu (Least Squares) & Ngoại suy**:
   - Trình bày đầy đủ ma trận thiết kế `A`, ma trận tích `A^T A`, vector `A^T y` và nghiệm hệ phương trình chuẩn `A^T A x = A^T y` cho cả mô hình tuyến tính và bậc hai.
   - Khi giải phương trình bậc hai để dự đoán thời điểm đạt ngưỡng `y`, **bắt buộc giải thích vì sao loại nghiệm âm** (thời gian/tháng phải dương `x > 0`).
   - Câu so sánh mô hình phải đủ **cả 2 vế**:
     1. So sánh định lượng (tổng bình phương sai số `SSE = ||Ax - y||^2` hoặc `R^2`) kết hợp nhận xét xu hướng dữ liệu (độ cong / tốc độ tăng).
     2. Nhận xét rõ **rủi ro của phép ngoại suy (extrapolation)** khi dự đoán xa ngoài khoảng dữ liệu quan sát.

8. **Bẫy dấu nguồn điện trong Mạch điện Kirchhoff**:
   - **Bắt buộc xuất PNG hình mạch điện từ PDF đề và xem bằng mắt** để xác định chính xác cực `(-)` và `(+)` của từng nguồn áp và chiều dòng quy ước.
   - Phát biểu rõ quy ước dấu nguồn: đi theo chiều dòng từ `(-)` sang `(+)` là `+V`, từ `(+)` sang `(-)` là `-V`.
   - Lập đủ số phương trình nút độc lập (Định luật Kirchhoff 1) và phương trình vòng độc lập (Định luật Kirchhoff 2), rồi giải hệ tường minh bằng **khử Gauss**.

### 2.2. Mạng máy tính (FLSM / VLSM & Định tuyến)
- Xác định đúng **lớp địa chỉ IP** (`10.0.0.0/8` lớp A, `172.16.0.0/16` lớp B, `192.168.x.0/24` lớp C) và Default Subnet Mask.
- Kiểm tra công thức số bit mượn `2^n >= số mạng con cần chia`, độ dài prefix mới, bước nhảy (block size) và số host khả dụng `2^h - 2`.
- Đảm bảo không trùng lặp dải IP, không gán địa chỉ Network hoặc Broadcast cho Router/PC, và lệnh định tuyến (`RIPv2` với `version 2`, `no auto-summary`, hoặc `EIGRP`/`OSPF` kèm đúng wildcard mask) khớp 100% bảng địa chỉ.

---

## 3. Danh mục kiểm tra trước khi nộp lên hệ thống nộp bài (LMS)

- [ ] **Định dạng tệp**: Xuất đúng `.pdf` theo yêu cầu (không nộp nhầm `.docx` nếu đề chỉ nhận `.pdf`).
- [ ] **Tên tệp nộp**: Đúng quy ước MSSV (ví dụ `SV000002_SV000001.pdf` hoặc `SV000001.pdf`). Nếu nộp bản tiếng Việt của báo cáo song ngữ, **đổi tên bỏ hậu tố `_VN`** trước khi tải lên.
- [ ] **Một ngôn ngữ duy nhất**: Không nộp đồng thời hai tệp EN và VN vào cùng một mục nộp bài.
- [ ] **Đúng lớp & đúng mục**: Kiểm tra nộp đúng mục `FinalReport` của lớp **Lý thuyết** hay lớp **Thực hành**.
- [ ] **Mọi thành viên đều nộp**: Nhóm 2 người thì **cả 2 sinh viên** đều phải nộp bài trên tài khoản hệ thống nộp bài (LMS) của mình (trừ khi thông báo ghi rõ chỉ nhóm trưởng nộp).
- [ ] **Tệp đính kèm bổ sung**: Rà thông báo giảng viên xem có bắt buộc kèm biểu mẫu tự đánh giá nhóm (`self-evaluation`) hay không.
- [ ] **Học vị giảng viên & tên chương**: Khớp 100% thực tế (`ThS.` tiếng Việt / `MIT.` tiếng Anh) và giữ đúng tên chương đề yêu cầu (ví dụ `CHƯƠNG 1. LỜI GIẢI` ứng với `Chapter 1: Solutions`).
- [ ] **Kiểm chứng PDF sau cùng**: Không lỗi field (`Error!`, `Bookmark not defined`), không rách dòng cuối bảng, không font CJK lạ, `/Author` đúng tên sinh viên.
