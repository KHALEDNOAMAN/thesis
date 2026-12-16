# Academic DOCX Studio

Plugin tổng hợp quy trình, mẫu trình bày, kho hướng dẫn theo 9 loại bài học thuật, chuẩn trích dẫn APA 7 / IEEE, bộ kiểm tra tự động và các script Word/PDF chất lượng cao theo chuẩn Trường Đại học Tôn Đức Thắng (TDTU) và phiếu bài làm tối giản (`SV000001.docx`).

## Thành phần đi kèm

- **`rules/AGENTS.md`**: Các quy tắc an toàn luôn bật khi thao tác với Word/PDF trên Windows (bảo vệ tệp gốc, xử lý file đang mở bằng `_Updated.docx`, đóng tiến trình `WINWORD` treo, cú pháp PowerShell 5.1).
- **`skills/academic-docx/SKILL.md`**: Quy trình 6 bước khép kín từ phân tích đề + rubric + soi hình vẽ, định tuyến loại tài liệu, kiểm chứng kỹ thuật/nguồn, dựng `.docx` chuẩn hóa & kiểm tra trước xuất (`check_docx.py`), xuất PDF qua Word COM, đến kiểm chứng trực quan PNG và đối chiếu đạo văn/AI.
- **`skills/academic-docx/references/`**:
  - `types/README.md` và 9 tệp phân loại chuyên sâu:
    - `types/essay_tieu_luan.md` (Tiểu luận lý luận chính trị & khoa học xã hội)
    - `types/lab_report.md` (Báo cáo thực hành / Phiếu nộp bài Lab)
    - `types/software_project_report.md` (Báo cáo đồ án phần mềm / Web / Mobile / CSDL)
    - `types/math_stem_solutions.md` (Bài giải Toán & STEM)
    - `types/network_exam.md` (Bài thi & Lab Mạng máy tính: FLSM/VLSM, RIPv2/EIGRP/OSPF, VLAN, ACL)
    - `types/research_report.md` (Báo cáo nghiên cứu khoa học / NCKH sinh viên)
    - `types/internship_report.md` (Báo cáo thực tập doanh nghiệp / tốt nghiệp)
    - `types/presentation_handout.md` (Tài liệu tóm tắt đi kèm slide 1–2 trang)
    - `types/exam_answer_sheet.md` (Phiếu trả lời bài thi tự luận / kiểm tra viết ngắn)
  - `profile_tdtu_report.md` & `profile_compact_answer.md`: Hai hồ sơ định dạng chuẩn (Profile A và Profile B).
  - `citation_guide.md`: Hướng dẫn trích dẫn APA 7 & IEEE đầy đủ (sách, chương sách, bài báo, website, văn bản pháp luật VN, bộ giáo trình Bộ GD&ĐT 2021 & Văn kiện Đại hội XIII đã xác minh ISBN).
  - `writing_quality.md`: Kỹ thuật viết Phần Mở đầu, Kết luận, đoạn lập luận chặt chẽ, liên kết đoạn tự nhiên và chống đạo văn.
  - `style_de_ai.md`, `rubric_checklist.md`, `pitfalls.md`: Xóa vết AI, bẫy mất điểm rubric và sổ tay lỗi kỹ thuật Word/OMML/PowerShell.
- **`skills/academic-docx/scripts/`**:
  - `docx_helpers.py`: Hàm dựng `.docx` dùng chung cho mọi loại tài liệu (`set_page_margins`, `add_heading_numbered`, `add_toc_field`, `add_bullets`, `add_code_block`, `add_figure`, `add_table_from_rows`, `add_reference_list`), tái sử dụng `omml_builder.py`.
  - `omml_builder.py`: Dựng công thức Word Equation (OMML), ma trận, caption động và `sanitize_docx_package`.
  - `check_docx.py`: CLI kiểm tra `.docx` trước khi xuất (thiếu `w:eastAsia`, dấu `—`/`–`, sáo ngữ AI đọc từ `style_de_ai.md`, heading bỏ cấp, caption gõ tĩnh, bảng thiếu `tblHeader`, đoạn trống liên tiếp, placeholder sót).
  - `export_pdf.py`: CLI cập nhật Mục lục/Danh mục hình bảng và xuất PDF vector qua Microsoft Word COM.
  - `audit_pdfs.py`: CLI kiểm tra `/Author`, font CJK fallback, token lỗi và xuất PNG từng trang.
  - `inspect_docx.py`: CLI đọc cấu trúc XML, lề, font, style và bảng của bất kỳ tệp `.docx` mẫu nào.
  - `examples/`: Bộ ví dụ tham chiếu cho báo cáo ĐSTT (`tdtu_report_vn/`), tiểu luận (`essay_example.py`) và bài thi mạng (`compact_answer_example.py`).

## Cách sử dụng

Chỉ cần gửi đề bài, rubric hoặc file mẫu và yêu cầu trực tiếp:
- *"Viết tiểu luận / báo cáo đồ án hoặc báo cáo cuối kỳ chuẩn mẫu Khoa TDTU và xuất PDF sạch vết AI"*
- *"Làm báo cáo thực hành lab, bài thi mạng hoặc phiếu trả lời tự luận gọn như SV000001.docx"*
- *"Kiểm tra, sửa lỗi định dạng/trích dẫn APA 7-IEEE, xóa vết AI và xuất lại PDF cho báo cáo này"*
