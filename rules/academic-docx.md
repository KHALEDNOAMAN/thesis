---
trigger: model_decision
description: Quy tắc bắt buộc khi soạn thảo, phản biện, kiểm tra đạo văn/văn AI hoặc xuất tệp Word (.docx) và PDF học thuật (Thesis).
---

# Thesis — Quy tắc An toàn cho Tác vụ Tài liệu Học thuật Word/PDF

Khi xử lý tác vụ soạn thảo, phản biện, kiểm tra đạo văn/văn phong AI hoặc xuất tệp `.docx` / `.pdf` học thuật:

1. **Chọn đúng skill trong bộ 3 kỹ năng của Thesis:**
   - Soạn thảo mới, sửa bản thảo, dựng công thức/hình biểu và xuất `.docx`/`.pdf` → nạp `academic-docx`.
   - Phản biện đa góc nhìn, chấm thử theo rubric, kiểm toán 7 lỗi nghiên cứu AI, soi hình vẽ và lập lộ trình sửa bài → nạp `academic-review` (tuân thủ luật chỉ đọc khi đang phản biện).
   - Kiểm tra đạo văn 7 tầng, quét văn AI / văn dịch tiếng Việt, giám định pháp y tệp và biên tập tự nhiên → nạp `academic-integrity`.
2. **Ngôn ngữ phản hồi:** Trả lời và giải thích bằng tiếng Việt rõ ràng, gần gũi; chỉ giữ tiếng Anh cho mã nguồn, tên hàm/API, đường dẫn, tên thư viện và thuật ngữ kỹ thuật.
3. **Truyền đoạn Python nhiều dấu nháy kép trên Windows:** Dùng here-string `@' ... '@ | python -` hoặc chạy từ tệp `.py`; trong PowerShell 5.1 dùng dấu `;` thay vì `&&`.
4. **Bảo vệ tệp gốc & xử lý khóa Word:** Không bao giờ ghi đè lên đề thi, rubric, template gốc hoặc tệp mẫu của người dùng — luôn ghi ra tệp đích mới. Nếu tệp `.docx` đích đang bị Microsoft Word khóa (PermissionError), lưu sang `<tên>_Updated.docx` và báo rõ đường dẫn cho người dùng.
5. **An toàn khi xuất PDF qua Word COM:** Trước khi gọi Word COM, đóng các tiến trình `WINWORD` treo cũ (`Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force`), xuất từng tệp một, xóa tệp khóa `~$*` còn sót và chủ động hủy tiến trình nếu treo quá 120 giây.
6. **Không tự ý thao tác Git:** Không chạy `git commit`, `git push`, `merge` hay `rebase` nếu người dùng không yêu cầu rõ ràng.
7. **Trung thực học thuật & kiểm chứng trước khi bàn giao:** Không bịa tài liệu tham khảo, không bịa số liệu, không dùng thủ thuật lách kiểm tra đạo văn; mọi bản `.docx` xuất ra phải đi qua `sanitize_docx_package` (giữ dấu trừ `U+2212` bền vững khi mở lại Word) và kiểm định `check_docx.py`.
