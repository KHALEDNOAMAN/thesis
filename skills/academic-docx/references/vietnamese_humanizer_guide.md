# Cẩm nang Làm sạch Văn phong Tiếng Việt Học thuật & Khử Văn dịch (Anti-Translationese)

Tài liệu tổng hợp kinh nghiệm biên tập văn bản học thuật tiếng Việt tự nhiên (học hỏi tinh thần từ `vietnamese-humanizer`, `viet-humanize`, `blader/humanizer`, ARS `writing_quality_check` và *Claim-Strength Ladder*).

> **Nguyên tắc vàng:** Mục tiêu là viết tiếng Việt học thuật rõ ràng, chặt chẽ, dễ đọc và trung thực — **không** dùng thủ thuật lách kiểm tra (chữ ẩn, ký tự đồng hình, bịa nguồn). Mọi thao tác biên tập bắt buộc **bảo toàn 100% số liệu, công thức, tên riêng, ngày tháng, trích dẫn và ý nghĩa phủ định**.

---

## 1. Bảng chuyển nhanh 10 dấu hiệu "văn dịch / văn AI" tiếng Việt

| Dấu hiệu thường gặp | Ví dụ nghe nặng mùi AI | Cách sửa tự nhiên, đúng văn phong sinh viên / nhà nghiên cứu |
|---|---|---|
| Mở bài lên gân, sáo rỗng | *"Trong kỷ nguyên chuyển đổi số mạnh mẽ hiện nay, công nghệ đóng vai trò then chốt..."* | Đi thẳng vào bài toán: *"Khi số lượng giao dịch tăng nhanh, hệ thống xử lý tuần tự gặp độ trễ cao..."* |
| Khung đối lập lặp *"Không chỉ X mà còn Y"* | *"Phương pháp này không chỉ giảm sai số mà còn tối ưu hóa hiệu năng một cách toàn diện."* | *"Phương pháp này giảm sai số RMSE xuống 0.14 và rút ngắn thời gian chạy còn một nửa."* |
| Rào đón thừa thãi | *"Điều quan trọng cần lưu ý là...", "Không thể phủ nhận rằng...", "Đáng chú ý là..."* | Xóa hẳn cụm rào đón, đưa ngay dữ kiện hoặc điều kiện lên đầu câu. |
| Cụm trạng từ *"một cách [tính từ]"* | *"Phân tích một cách hệ thống và chặt chẽ..."* | Đổi thành hành động cụ thể: *"Phân tích lần lượt theo ba tiêu chí độ chính xác, độ trễ và chi phí."* |
| Bị động dịch sát *"được thực hiện bởi"* | *"Quá trình kiểm định được thực hiện bởi thuật toán khử Gauss."* | Chuyển chủ động: *"Ta áp dụng thuật toán khử Gauss để kiểm định hệ phương trình."* |
| Liệt kê bộ ba máy móc (*Rule of Three*) | Đoạn nào cũng chia đúng 3 tính từ *"nhanh chóng, chính xác và hiệu quả"*. | Số ý bám theo dữ liệu thực tế (2 ý chắc chắn tốt hơn 3 ý độn thêm cho đủ bộ). |
| Tường gạch đầu dòng `**Nhãn:** nội dung` | 8 gạch đầu dòng liên tiếp đều có cấu trúc in đậm trước dấu hai chấm. | Gom thành 1–2 đoạn văn 4–6 câu có mạch lập luận liên kết. |
| Lạm dụng dấu gạch ngang dài `—` | Chèn `—` giữa câu để giải thích khắp toàn bài. | Dùng dấu phẩy, dấu ngoặc đơn hoặc tách thành câu ngắn độc lập. |
| Lặp từ nối đầu đoạn | Mở liên tiếp 4 đoạn bằng *"Hơn nữa,"*, *"Bên cạnh đó,"*, *"Ngoài ra,"*, *"Tóm lại,"*. | Nối ý bằng khái niệm ở cuối đoạn trước (*semantic bridging*). |
| Câu kết kiểu chatbot xã giao | *"Tương lai của hướng nghiên cứu này chắc chắn sẽ vô cùng hứa hẹn."* | Nêu đúng giới hạn hiện tại và 1–2 hướng mở rộng đo được. |

---

## 2. Bậc thang Khẳng định (Claim-Strength Ladder)

Khi chỉnh sửa hoặc tóm tắt, tuyệt đối không âm thầm nâng hoặc hạ bậc khẳng định của kết luận nếu không có bằng chứng mới:

```text
gợi ý / phù hợp với (yếu nhất)
  < có tương quan / liên hệ với
    < dự báo được
      < góp phần vào
        < tác động / ảnh hưởng đến
          < gây ra / chứng minh trực tiếp (mạnh nhất — đòi hỏi bằng chứng nhân quả hoặc chứng minh toán học)
```

- Nghiên cứu quan sát / hồi quy OLS trên mẫu nhỏ chỉ dừng ở mức **"có mối liên hệ / phù hợp tốt trong khoảng dữ liệu khảo sát"**, không tự đẩy lên **"gây ra"** hay **"chứng minh tuyệt đối"**.
- Không xóa bỏ các mệnh đề rào giới hạn hợp lệ (*"trong phạm vi mẫu 5 tháng"*, *"khi giả định phương sai không đổi"*).

---

## 3. Quy trình 3 bước làm mượt đoạn văn mà không sai lệch sự thật

1. **Khóa các phần tử bất biến**: đánh dấu toàn bộ con số, đơn vị, công thức, tên định lý, trích dẫn `(Tác giả, Năm)` và từ phủ định (*không*, *chưa*, *ngoại trừ*).
2. **Cắt câu rườm rà và thay đổi nhịp câu**: xen kẽ câu ngắn chốt luận điểm (10–16 từ) với câu giải thích vừa phải (20–32 từ); tránh 5 câu liên tiếp dài bằng nhau.
3. **Kiểm tra lại bằng công cụ định lượng**: chạy `python scripts/integrity/cli.py --target "<file.docx>"` để xác nhận `prose_only_ai_score < 25` và `evasion_cheat_detected = False`, sau đó chạy lại `check_docx.py --strict`.
