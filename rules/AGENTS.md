# Academic DOCX Studio — Quy tắc luôn bật cho tác vụ Word/PDF học thuật

Khi xử lý tác vụ soạn thảo, chỉnh sửa, kiểm định hoặc xuất tệp `.docx` / `.pdf` học thuật:

1. **Nạp skill trước khi thực thi:** Luôn đọc và tuân thủ đầy đủ quy trình trong skill `academic-docx` trước khi tạo mới hoặc chỉnh sửa bất kỳ báo cáo, bài thi hay phiếu bài làm nào.
2. **Ngôn ngữ phản hồi:** Trả lời và giải thích bằng tiếng Việt; chỉ giữ tiếng Anh cho mã nguồn, tên hàm/API, đường dẫn, tên thư viện và thuật ngữ kỹ thuật.
3. **Cú pháp PowerShell 5.1 (Windows):** Luôn nối nhiều lệnh bằng `;` (tuyệt đối không dùng `&&` hay `||`). Khi truyền đoạn Python có dấu nháy kép, dùng here-string `@' ... '@ | python -` hoặc chạy từ tệp `.py`.
4. **Bảo vệ tệp gốc & xử lý khóa Word:** Không bao giờ ghi đè lên đề thi, rubric, template gốc hoặc tệp mẫu của người dùng — luôn ghi ra tệp đích mới. Nếu tệp `.docx` đích đang bị Microsoft Word khóa (PermissionError), lưu sang `<tên>_Updated.docx` và báo rõ đường dẫn cho người dùng.
5. **An toàn khi xuất PDF qua Word COM:** Trước khi gọi Word COM, đóng các tiến trình `WINWORD` treo cũ (`Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force`), xuất từng tệp một, xóa tệp khóa `~$*` còn sót, và chủ động hủy tiến trình nếu treo quá 120 giây thay vì chờ vô hạn.
6. **Không tự ý thao tác Git:** Không chạy `git commit`, `git push`, `merge` hay `rebase` nếu người dùng không yêu cầu rõ ràng.
7. **Tuân thủ chỉnh sửa từ người dùng:** Khi người dùng góp ý về phong cách trình bày, câu chữ, bảng biểu hay cấu trúc, áp dụng chính xác theo yêu cầu rồi chạy kiểm chứng lại trước khi báo hoàn thành.
