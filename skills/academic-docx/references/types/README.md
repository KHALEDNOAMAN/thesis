# Bảng định tuyến các loại tài liệu học thuật (`references/types/`)

Ngay ở **Bước 1** của quy trình `academic-docx`, đối chiếu đề bài với bảng dưới đây để chọn đúng loại tài liệu, đúng hồ sơ định dạng (Profile A hoặc Profile B) và đọc tệp hướng dẫn tương ứng trước khi lập dàn ý.

| Đề bài yêu cầu / từ khóa nhận diện | Loại tài liệu | Profile khuyến nghị | Tệp hướng dẫn chi tiết |
| --- | --- | --- | --- |
| Tiểu luận Triết học Mác - Lênin, KTCT, CNXHKH, Tư tưởng Hồ Chí Minh, Lịch sử Đảng, Pháp luật đại cương, môn xã hội | Tiểu luận lý luận & xã hội | **Profile A** (hoặc mẫu riêng của Khoa/GV) | [essay_tieu_luan.md](essay_tieu_luan.md) |
| Báo cáo thực hành, Phiếu nộp bài Lab (`Lab 1..10`, PPLT, CSDL, Hệ điều hành, Lập trình Web) | Báo cáo thực hành / Lab | **Mẫu phiếu Lab của GV** hoặc **Profile B** | [lab_report.md](lab_report.md) |
| Đồ án môn học, Đồ án 1/2, Đồ án ứng dụng, báo cáo dự án Web / Mobile / CSDL / AI | Báo cáo đồ án phần mềm | **Profile A** (khung 5 chương phổ biến) | [software_project_report.md](software_project_report.md) |
| Giải bài tập cuối kỳ / giữa kỳ Toán cao cấp, Đại số tuyến tính, Giải tích, Xác suất thống kê, Vật lý, Mạch điện | Bài giải Toán / STEM | **Profile A** (báo cáo) hoặc **Profile B** (bài tập tuần) | [math_stem_solutions.md](math_stem_solutions.md) |
| Thi thực hành / bài lab Mạng máy tính: FLSM, VLSM, RIPv2, EIGRP, OSPF, VLAN, ACL, NAT, Packet Tracer | Bài thi & Lab Mạng máy tính | **Profile B** (`SV000001.docx`) | [network_exam.md](network_exam.md) |
| Đề tài NCKH sinh viên, bài báo khoa học, báo cáo thực nghiệm có tổng quan tài liệu & đánh giá định lượng | Báo cáo nghiên cứu / NCKH | **Profile A** (hoặc mẫu hội nghị IEEE/APA) | [research_report.md](research_report.md) |
| Báo cáo thực tập doanh nghiệp, thực tập tốt nghiệp, nhật ký thực tập theo tuần | Báo cáo thực tập | **Profile A** (khung 4 chương phổ biến) | [internship_report.md](internship_report.md) |
| Tài liệu phát tay đi kèm slide thuyết trình, tóm tắt báo cáo 1–2 trang cho nhóm thuyết trình | Tài liệu đi kèm thuyết trình (Handout) | **Profile B** (cô đọng 1–2 trang) | [presentation_handout.md](presentation_handout.md) |
| Phiếu trả lời thi tự luận, kiểm tra giữa kỳ/cuối kỳ viết ngắn, bài tập trả lời câu hỏi theo số câu | Phiếu trả lời bài thi tự luận | **Profile B** (`SV000001.docx`) | [exam_answer_sheet.md](exam_answer_sheet.md) |

---

## Nguyên tắc xử lý khi đề bài lai giữa hai loại

1. **Ưu tiên mẫu chính thức của giảng viên/Khoa**: Nếu đề đính kèm `.docx`/`.dotx` (như `Template_VN.dotx`, `Template_EN.docx`, `Phieu_nop_bai_Lab*.docx`), luôn soi thông số thực tế bằng [../../scripts/inspect_docx.py](../../scripts/inspect_docx.py) và bám mẫu đó trước tiên.
2. **Kết hợp nội dung khi cần**: Ví dụ một đồ án phần mềm có phần thực nghiệm mô hình AI có thể lấy khung 5 chương từ [software_project_report.md](software_project_report.md) kết hợp mục phương pháp thực nghiệm và bảng chỉ số đánh giá từ [research_report.md](research_report.md).
3. **Không đoán quy định thiếu dữ liệu**: Nếu thông số riêng của Khoa (lề, cỡ chữ, kiểu trích dẫn APA hay IEEE, số trang tối thiểu) không có trong đề bài, ghi rõ *"cần đối chiếu thông báo giảng viên"* thay vì tự suy diễn.
4. **Luôn kết hợp 3 tài liệu nền**:
   - Trích dẫn & nguồn thật: [../citation_guide.md](../citation_guide.md)
   - Chất lượng lập luận & chống đạo văn: [../writing_quality.md](../writing_quality.md)
   - Xóa vết AI & vệ sinh pháp y PDF: [../style_de_ai.md](../style_de_ai.md)
