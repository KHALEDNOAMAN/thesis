# Giao thức Phản biện Đa góc nhìn & Kiểm toán 7 Lỗi Nghiên cứu AI

Tài liệu tham chiếu chi tiết cho skill `academic-review`, tổng hợp và Việt hóa tinh hoa từ `Imbad0202/academic-research-skills` (hội đồng phản biện đa góc nhìn, kiểm định 7 chế độ lỗi nghiên cứu AI theo Lu et al. 2026, chuẩn hóa mức nghiêm trọng theo chuẩn ngành, kiểm tra công bằng hình thức văn bản và kiểm định thị giác hình vẽ).

---

## 1. Bảng Kiểm toán 7 Chế độ Lỗi Nghiên cứu AI (Lu et al., 2026)

Khi phản biện bất kỳ báo cáo nghiên cứu, đồ án dữ liệu hay bài giải kỹ thuật nào, đánh giá rõ từng chế độ theo 4 trạng thái: **`RULED_OUT`** (đã loại trừ bằng bằng chứng), **`SUSPECTED`** (có dấu hiệu nghi vấn), **`INSUFFICIENT_EVIDENCE`** (thiếu log/dữ liệu gốc để kiểm chứng), hoặc **`NOT_APPLICABLE`** (không áp dụng, ví dụ bài giải toán thuần suy diễn không chạy thực nghiệm tự thu thập).

| Chế độ | Tên lỗi | Dấu hiệu nhận diện cần soi |
|---|---|---|
| **Mode 1** | Lỗi cài đặt lọt tự kiểm tra (*Implementation bug*) | Con số tròn bất thường, khoảng tin cậy giống hệt nhau, phép toán/dấu trừ sai mà kết luận vẫn xuôi tai. |
| **Mode 2** | Trích dẫn ảo (*Hallucinated citation*) | Nguồn không tồn tại, sai năm/tác giả/NXB, DOI/ISBN sai, hoặc trích nguồn thật để chứng minh điều nguồn đó không nói (lỗi quy gán L3). |
| **Mode 3** | Kết quả thực nghiệm bịa (*Hallucinated result*) | Báo cáo tăng `X%` hoặc chạy `N` lần thử nhưng không khớp bảng số liệu/biểu đồ hay không có nhật ký chạy thực tế. |
| **Mode 4** | Lợi dụng đường tắt (*Shortcut reliance*) | Đạt điểm cao nhờ đặc trưng nhiễu/trùng dữ liệu rò rỉ hoặc thiếu thí nghiệm cắt giảm (*ablation*) đối chứng. |
| **Mode 5** | Diễn giải lỗi thành "phát hiện mới" (*Bug-as-insight*) | Viết *"bất ngờ thay / trái với giả thuyết"* cho kết quả dị biệt mà không có dẫn chứng lý thuyết hay kiểm thử lại từ đầu. |
| **Mode 6** | Bịa quy trình phương pháp (*Methodology fabrication*) | Phần Phương pháp mô tả siêu tham số, bước tiền xử lý hoặc cỡ mẫu khác với những gì thực sự thể hiện ở bảng/code. |
| **Mode 7** | Khóa khung tư duy sớm (*Frame-lock*) | Chọn sai mô hình hoặc câu hỏi từ đầu nhưng các phần sau chỉ cố bảo vệ phương án cũ thay vì đặt lại giả định gốc. |

---

## 2. Hợp đồng Bằng chứng Neo & Mức Nghiêm trọng (Evidence-Anchored Findings)

Mọi nhận xét `CRITICAL` hoặc `MAJOR` **bắt buộc** phải có một mỏ neo bằng chứng cụ thể (tuyệt đối không chê chung chung):

- **`text:`** Trích nguyên văn ≤ 25 từ kèm vị trí mục/trang (ví dụ: `text: Mục 2.1, tr. 5 "tổng xe vào trừ tổng xe ra"`).
- **`equation:`** Tên công thức hoặc bước biến đổi (ví dụ: `equation: Bài 3(a), tổ hợp dòng R1 - R2 + R3 - R4 - R5`).
- **`table:` / `figure:`** Tên bảng/hình và giá trị/vùng ảnh bị lỗi (ví dụ: `figure: Hình 1.3 — nhãn legend 6pt khó đọc ở góc trên trái`).
- **`absence:`** Khi chỉ ra phần bị thiếu, phải ghi rõ nơi đã kiểm tra: `absence: Chương 2 — thiếu định nghĩa SST; đã kiểm tra Mục 2.1 và Danh mục viết tắt`.

### Phân bậc Mức độ theo Tác động Quyết định (Decision Impact)
- **`CRITICAL`**: Một mình lỗi này đủ làm sụp đổ kết luận cốt lõi, sai đáp số chính, bịa nguồn/số liệu hoặc vi phạm quy định sống còn (sai mẫu khoa/trường gây 0 điểm).
- **`MAJOR`**: Làm suy yếu đáng kể lập luận, tính nhất quán phương pháp hoặc gây mất điểm rubric rõ rệt, cần sửa đáng kể trước khi nộp.
- **`MINOR`**: Lỗi diễn đạt, chính tả, kỷ luật viết tắt, tinh chỉnh hình biểu giúp bài sạch đẹp hơn nhưng không đổi kết quả chính.

---

## 3. Ba Cơ chế Chống Thiên lệch Phản biện

1. **Hiệu chuẩn Chuẩn ngành (*Field-Norm Calibration*)**: không áp đặt chuẩn của lĩnh vực khác làm lỗi `CRITICAL/MAJOR` (ví dụ không đòi kiểm định lâm sàng cho một đồ án web hoặc đòi `R² > 0.9` cho dữ liệu khảo sát xã hội). Nếu không chỉ ra được chuẩn mực chính thức của ngành/rubric, hạ xuống `MINOR`.
2. **Công bằng Hình thức (*Surface-Form Parity*)**: đánh giá lập luận dựa trên bằng chứng thực tế trong bài, không thiên vị câu viết bóng bẩy dùng thuật ngữ kêu và không xem nhẹ góp ý viết mộc mạc nhưng đúng bản chất.
3. **Ngưỡng Nhượng bộ cho Devil's Advocate (*Concession Threshold Protocol*)**: khi tác giả phản hồi lại lỗi của Devil's Advocate trong vòng sửa bài, chấm điểm phản hồi từ 1 đến 5:
   - **5/5**: Đưa ra chứng minh/bằng chứng mới tháo gỡ hoàn toàn gốc vấn đề → Rút lỗi.
   - **4/5**: Giảm đáng kể tác động của lỗi → Hạ bậc nghiêm trọng (ví dụ `CRITICAL` → `MAJOR`).
   - **≤ 3/5**: Chỉ giải thích vòng vo hoặc lặp lại ý cũ → Giữ nguyên phát hiện và nhắc lại điểm cốt lõi chưa được giải quyết.
   - Không nhượng bộ liên tiếp hai lần chỉ vì tác giả tranh luận nhiều lần; áp lực lặp lại không phải là bằng chứng.

---

## 4. Checklist Soi Hình biểu bằng Mắt (VLM Figure Audit)

Với mỗi ảnh PNG biểu đồ/sơ đồ xuất từ `audit_pdfs.py`, kiểm tra đủ 6 tiêu chí:
1. **Độ sạch nền**: không còn bóng mờ watermark hay nền xám loang của ảnh cắt dán.
2. **Độ rõ chữ ở mức in 100%**: tiêu đề trục, đơn vị, số liệu và hộp chú giải (`legend`) không chồng chéo, không nhỏ li ti.
3. **Khớp 100% với văn xuôi & bảng**: ký hiệu nút (`J1..J4`), chiều dòng điện, ngưỡng dự báo (`y = 20°`) và hệ số trên hình khớp hoàn toàn với phương trình trong bài.
4. **Cắt xén & biên lề**: không bị mất dấu ngoặc, mất mũi tên hay tràn lề trang.
5. **Caption & tham chiếu**: Hình có chú thích ngay phía dưới và được nhắc tới trong đoạn văn trước đó.
6. **Khả năng phân biệt khi in trắng đen**: các đường vẽ khác nhau nên phân biệt bằng cả màu sắc lẫn nét vẽ/ký hiệu điểm (`marker`).

---

## 5. Quy tắc Chuẩn Ký hiệu Biến đổi Sơ cấp theo Dòng (Khử Gauss / Gauss-Jordan)

Khi thẩm định bài giải Đại số tuyến tính hoặc STEM có trình bày chuỗi biến đổi ma trận $M \xrightarrow{\text{ERO}} M'$:
- **Mỗi mũi tên đơn chỉ tham chiếu các dòng của ma trận đứng ngay bên trái mũi tên ($M$)**: chỉ được xếp chồng nhiều phép biến đổi lên cùng một mũi tên khi chúng **độc lập dữ liệu** (không gán đè cùng một dòng $R_i$ hai lần — *WAW hazard*, và không dùng một dòng vừa bị sửa đổi làm dòng khử ở phép kế tiếp ngay trên cùng mũi tên đó — *RAW hazard*, ví dụ `R₁ ← −R₁; R₂ ← R₂ − 2R₁`).
- Mọi tổ hợp tuần tự nhiều vòng khử phải tách ra các mũi tên riêng kèm ma trận trung gian để người chấm kiểm chứng trực tiếp từng bước mà không hiểu nhầm thành lỗi ngược dấu.
