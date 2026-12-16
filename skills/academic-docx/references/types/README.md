# Bảng định tuyến 13 loại tài liệu học thuật (`references/types/`)

Ngay ở **Bước 1** của quy trình `academic-docx`, đối chiếu đề bài (hoặc kết quả `detected_genre` từ `scripts/intake_confidence.py`) với bảng dưới đây để chọn đúng `genre_id`, đúng hồ sơ định dạng (Profile A hoặc Profile B), đúng luật kiểm định trong [../mandatory_rules.toml](../mandatory_rules.toml) và đọc tệp hướng dẫn chi tiết trước khi lập dàn ý.

| STT | `genre_id` chuẩn | Đề bài yêu cầu / từ khóa nhận diện | Loại tài liệu | Profile khuyến nghị | Tệp hướng dẫn chi tiết |
| --- | --- | --- | --- | --- | --- |
| 1 | `thesis_capstone` | Khóa luận tốt nghiệp, luận văn tốt nghiệp, đồ án tốt nghiệp bảo vệ hội đồng, capstone thesis | Khóa luận / Luận văn tốt nghiệp | **Profile A** (khung 5 chương chuẩn quy chế) | [thesis_capstone.md](thesis_capstone.md) |
| 2 | `essay_political_social` | Tiểu luận Triết học Mác - Lênin, KTCT, CNXHKH, Tư tưởng Hồ Chí Minh, Lịch sử Đảng, Pháp luật đại cương, môn xã hội | Tiểu luận lý luận & xã hội | **Profile A** (hoặc mẫu riêng của đơn vị đào tạo) | [essay_tieu_luan.md](essay_tieu_luan.md) |
| 3 | `case_study_econ_biz` | Case study doanh nghiệp, quản trị chiến lược (SWOT, PESTEL, Porter), phân tích tài chính, tình huống pháp lý (IRAC) | Báo cáo Case Study Kinh tế / Quản trị / Luật | **Profile A** (có Executive Summary) | [case_study_econ_biz.md](case_study_econ_biz.md) |
| 4 | `research_imrad` | Đề tài NCKH sinh viên, bài báo khoa học, báo cáo thực nghiệm IMRaD có tổng quan tài liệu, baseline & đánh giá định lượng | Báo cáo nghiên cứu / NCKH (IMRaD) | **Profile A** (hoặc mẫu hội nghị IEEE/APA) | [research_report.md](research_report.md) |
| 5 | `literature_review` | Tổng quan tài liệu hệ thống, Systematic Literature Review (SLR), Scoping Review, sơ đồ sàng lọc PRISMA 2020 | Tổng quan tài liệu hệ thống (PRISMA) | **Profile A** (khung PRISMA 2020) | [literature_review.md](literature_review.md) |
| 6 | `data_regression_report` | Phân tích dữ liệu thống kê, hồi quy tuyến tính/đa biến/đa thức, Kinh tế lượng (OLS, ANOVA, VIF, Shapiro-Wilk, Breusch-Pagan) | Báo cáo phân tích dữ liệu & hồi quy | **Profile A** (chuẩn APA 7 JARS-Quant) | [data_regression_report.md](data_regression_report.md) |
| 7 | `software_project` | Đồ án môn học, Đồ án 1/2, Đồ án ứng dụng, báo cáo dự án Web / Mobile / CSDL / AI có SRS, Use Case, ERD, Test Case | Báo cáo đồ án phần mềm | **Profile A** (khung 5 chương phổ biến) | [software_project_report.md](software_project_report.md) |
| 8 | `lab_report` | Báo cáo thực hành, Phiếu nộp bài Lab (`Lab 1..10`, PPLT, CSDL, Hệ điều hành, Lập trình Web) | Báo cáo thực hành / Lab | **Mẫu phiếu Lab của GV** hoặc **Profile B** | [lab_report.md](lab_report.md) |
| 9 | `math_stem_solutions` | Giải bài tập cuối kỳ / giữa kỳ Toán cao cấp, Đại số tuyến tính, Giải tích, Xác suất thống kê, Vật lý, Mạch điện | Bài giải Toán / STEM | **Profile A** (báo cáo) hoặc **Profile B** (bài tập tuần) | [math_stem_solutions.md](math_stem_solutions.md) |
| 10 | `network_exam` | Thi thực hành / bài lab Mạng máy tính: FLSM, VLSM, RIPv2, EIGRP, OSPF, VLAN, ACL, NAT, Packet Tracer | Bài thi & Lab Mạng máy tính | **Profile B** (`SV000001.docx`) | [network_exam.md](network_exam.md) |
| 11 | `internship_report` | Báo cáo thực tập doanh nghiệp, thực tập tốt nghiệp, nhật ký thực tập theo tuần, tuân thủ bảo mật NDA | Báo cáo thực tập | **Profile A** (khung 4 chương phổ biến) | [internship_report.md](internship_report.md) |
| 12 | `presentation_handout` | Tài liệu phát tay đi kèm slide thuyết trình, tóm tắt báo cáo 1-2 trang cho nhóm thuyết trình/seminar | Tài liệu đi kèm thuyết trình (Handout) | **Profile B** (cô đọng 1-2 trang) | [presentation_handout.md](presentation_handout.md) |
| 13 | `exam_answer_sheet` | Phiếu trả lời thi tự luận, kiểm tra giữa kỳ/cuối kỳ viết ngắn, bài tập trả lời câu hỏi theo số câu | Phiếu trả lời bài thi tự luận | **Profile B** (`SV000001.docx`) | [exam_answer_sheet.md](exam_answer_sheet.md) |

---

## Nguyên tắc xử lý khi đề bài lai giữa hai loại

1. **Ưu tiên mẫu chính thức của giảng viên / đơn vị đào tạo**: Nếu đề đính kèm `.docx`/`.dotx` (như `Template_VN.dotx`, `Template_EN.docx`, `Phieu_nop_bai_Lab*.docx`), luôn soi thông số thực tế bằng [../../scripts/inspect_docx.py](../../scripts/inspect_docx.py) và bám mẫu đó trước tiên.
2. **Kết hợp nội dung khi cần**: Ví dụ một khóa luận tốt nghiệp hoặc đồ án phần mềm có phần thực nghiệm hồi quy/AI có thể lấy khung 5 chương từ [thesis_capstone.md](thesis_capstone.md) hoặc [software_project_report.md](software_project_report.md) kết hợp tiêu chuẩn báo cáo định lượng và chẩn đoán từ [data_regression_report.md](data_regression_report.md) hoặc [research_report.md](research_report.md).
3. **Không đoán quy định thiếu dữ liệu**: Nếu thông số riêng của đơn vị đào tạo (lề, cỡ chữ, kiểu trích dẫn APA hay IEEE, số trang tối thiểu) không có trong đề bài, ghi rõ *"cần đối chiếu thông báo giảng viên"* thay vì tự suy diễn.
4. **Luôn kết hợp 5 tài liệu nền**:
   - Bộ luật bắt buộc cấp máy: [../mandatory_rules.toml](../mandatory_rules.toml)
   - Quy định học thuật cấp sâu (ISO 80000-2, APA 7 JARS, IEEE, SRS, PRISMA, NDA): [../deep_regulations.md](../deep_regulations.md)
   - Trích dẫn & nguồn thật: [../citation_guide.md](../citation_guide.md) và [../quick_sources.toml](../quick_sources.toml)
   - Chất lượng lập luận & chống đạo văn: [../writing_quality.md](../writing_quality.md)
   - Xóa vết AI & vệ sinh pháp y PDF: [../style_de_ai.md](../style_de_ai.md)
