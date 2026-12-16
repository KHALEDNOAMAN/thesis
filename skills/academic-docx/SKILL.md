---
name: academic-docx
description: Quy trình chuẩn soạn thảo, kiểm chứng kỹ thuật/toán, trích dẫn APA 7/IEEE, xóa vết AI, làm sạch metadata và xuất PDF cho mọi loại bài học thuật Word (`.docx`) và PDF: tiểu luận lý luận/xã hội, báo cáo thực hành/lab, báo cáo đồ án phần mềm/web/CSDL, báo cáo thực tập, báo cáo nghiên cứu/NCKH, bài giải toán/STEM, bài thi mạng máy tính, tài liệu đi kèm slide và phiếu trả lời tự luận theo mẫu báo cáo của khoa/trường hoặc phiếu tối giản (`SV000001.docx`). Dùng khi người dùng yêu cầu viết tiểu luận, làm báo cáo lab/đồ án/thực tập/NCKH, giải bài thi Word/PDF, chỉnh sửa file `.docx`, xuất PDF chuẩn, đối chiếu đề và rubric, hoặc rà soát đạo văn và dấu vết AI.
---

# Thesis — Quy trình làm tiểu luận, báo cáo & bài thi Word/PDF chuyên sâu

Skill này chuẩn hóa toàn bộ quy trình 6 bước từ lúc tiếp nhận đề bài đến khi kiểm chứng trực quan PDF cuối cùng, bao phủ đầy đủ 9 loại tài liệu học thuật phổ biến, bảo đảm đúng mẫu, đúng kiến thức, đúng trích dẫn APA 7 / IEEE, đúng rubric và sạch vết AI lẫn metadata rác.

## Bước 0 — Tiếp nhận & phân tích đề, rubric, hình vẽ

1. Đọc toàn văn tệp **đề bài**, tệp **rubric** và mọi **template/tệp mẫu** (`.docx`, `.dotx`, `Phieu_nop_bai_Lab*.docx`) mà người dùng cung cấp. Nếu có tệp `.docx` mẫu cần bám style, chạy ngay [scripts/inspect_docx.py](scripts/inspect_docx.py) để nắm chính xác khổ giấy, lề, font, bảng và style thực tế:
   ```powershell
   python scripts\inspect_docx.py "<duong_dan_mau.docx>"
   ```
2. **Bắt buộc xuất PNG và xem bằng mắt mọi hình vẽ trong đề** (sơ đồ mạng, mạch điện, đồ thị giao thông, sơ đồ UML/ERD, bảng số liệu ảnh) bằng `fitz` (PyMuPDF) rồi đọc ảnh qua `read_file` — tuyệt đối không tin phần trích xuất text thuần cho cực nguồn `(+)/(-)`, chiều mũi tên hay tên cổng Router.
3. Trích xuất toàn bộ quy định bắt buộc:
   - Quy mô nhóm, quy tắc đặt tên tệp nộp (ví dụ `MSSV1_MSSV2.pdf`), định dạng bắt buộc (`.pdf` hay `.docx`), nơi nộp (lớp Lý thuyết hay Thực hành), yêu cầu kèm tệp `self-evaluation` hay mã nguồn.
   - Cấu trúc chương mục đề quy định (ví dụ đề ghi `Chapter 1: Solutions` → giữ nguyên đánh số `CHƯƠNG 1. LỜI GIẢI`). Nếu thiếu quy định riêng của Khoa (lề, giãn dòng, chuẩn trích dẫn), ghi chú *"cần đối chiếu thông báo giảng viên"* thay vì tự đoán.
   - Bảng điểm và toàn bộ từng mốc chấm điểm trong rubric → lập bảng ánh xạ `Tiêu chí Rubric -> Vị trí đáp ứng trong bài`.
4. Chỉ hỏi lại người dùng (ưu tiên `ask_question` có phương án `(Recommended)`) khi có mâu thuẫn hoặc lựa chọn ảnh hưởng lớn tới điểm số/quy định nộp bài.

## Bước 1 — Chọn loại tài liệu & hồ sơ định dạng (Document Type & Profile)

1. **Xác định đúng loại tài liệu** bằng bảng định tuyến tại [references/types/README.md](references/types/README.md), rồi **đọc tệp hướng dẫn chi tiết** của đúng loại đó:
   - Tiểu luận lý luận/xã hội: [references/types/essay_tieu_luan.md](references/types/essay_tieu_luan.md)
   - Báo cáo thực hành / Phiếu Lab: [references/types/lab_report.md](references/types/lab_report.md)
   - Báo cáo đồ án phần mềm / Web / CSDL: [references/types/software_project_report.md](references/types/software_project_report.md)
   - Bài giải Toán / STEM: [references/types/math_stem_solutions.md](references/types/math_stem_solutions.md)
   - Bài thi & Lab Mạng máy tính: [references/types/network_exam.md](references/types/network_exam.md)
   - Báo cáo nghiên cứu / NCKH sinh viên: [references/types/research_report.md](references/types/research_report.md)
   - Báo cáo thực tập doanh nghiệp: [references/types/internship_report.md](references/types/internship_report.md)
   - Tài liệu phát tay đi kèm slide (1–2 trang): [references/types/presentation_handout.md](references/types/presentation_handout.md)
   - Phiếu trả lời bài thi tự luận / câu hỏi ngắn: [references/types/exam_answer_sheet.md](references/types/exam_answer_sheet.md)
2. **Chọn hồ sơ định dạng (Profile)**:
   - **Profile A — Báo cáo/tiểu luận chính thức theo mẫu của khoa/trường** → đọc [references/profile_formal_report.md](references/profile_formal_report.md). Dùng khi đề yêu cầu bám mẫu chính thức của đơn vị đào tạo (báo cáo cuối kỳ, tiểu luận, đồ án, thực tập, NCKH).
   - **Profile B — Phiếu trả lời tối giản** → đọc [references/profile_compact_answer.md](references/profile_compact_answer.md). Dùng khi làm bài thi thực hành/tự luận, bài lab tự dựng, bài thi mạng (`SV000001.docx`) hoặc handout 1–2 trang.
3. **Nạp bộ quy chuẩn viết & trích dẫn**:
   - Quy cách trích dẫn **APA 7 & IEEE** và kho nguồn đã xác minh: [references/citation_guide.md](references/citation_guide.md).
   - Kỹ thuật viết Mở đầu, Kết luận, lập luận chặt và chống đạo văn: [references/writing_quality.md](references/writing_quality.md).

## Bước 2 — Kiểm chứng kỹ thuật, toán học & nguồn tài liệu TRƯỚC khi viết

1. **Với bài Toán / STEM / Mạng / Lập trình**: Viết script Python kiểm chứng độc lập bằng `numpy`, `fractions`, `ipaddress` hoặc chạy biên dịch/kiểm thử mã nguồn thật (`sympy` và `pytest` không cài sẵn trên máy). Mọi con số, ma trận, dải IP, đầu ra chương trình đưa vào `.docx` phải khớp 100% kết quả chạy thực tế.
2. **Với tiểu luận / đồ án / NCKH / thực tập**: Mọi số liệu thực trạng, văn bản quy phạm pháp luật, giáo trình, bài báo khoa học đều phải xác minh tên thật, năm, nhà xuất bản và **ISBN/DOI** (nếu có) qua tài liệu người dùng cung cấp hoặc `search_web` — **tuyệt đối không bịa nguồn hay bịa số liệu**.

## Bước 3 — Dựng tệp `.docx` chuẩn cấu trúc, sạch vết AI & kiểm tra trước xuất

1. **Dùng thư viện dựng DOCX chuẩn hóa**:
   - Hàm bố cục dùng chung cho mọi loại bài tại [scripts/docx_helpers.py](scripts/docx_helpers.py): `set_page_margins`, `add_heading_numbered`, `add_toc_field`, `add_bullets`, `add_code_block`, `add_figure`, `add_table_from_rows`, `add_reference_list`.
   - Công thức **Word Equation (OMML)** thật (`Cambria Math`), caption động (`STYLEREF 1` + `SEQ`), `TOF` và chuẩn hóa font tại [scripts/omml_builder.py](scripts/omml_builder.py).
   - Tham khảo mẫu thực tế tại [scripts/examples/formal_report_vn/](scripts/examples/formal_report_vn/) (Profile A — báo cáo học thuật), [scripts/examples/essay_example.py](scripts/examples/essay_example.py) (Profile A — tiểu luận lý luận) hoặc [scripts/examples/compact_answer_example.py](scripts/examples/compact_answer_example.py) (Profile B — bài thi mạng).
   - Tránh toàn bộ bẫy kỹ thuật đã ghi nhận trong [references/pitfalls.md](references/pitfalls.md).
2. **Áp dụng nghiêm ngặt [references/style_de_ai.md](references/style_de_ai.md) và [references/writing_quality.md](references/writing_quality.md)**:
   - Giọng văn sinh viên học thuật tự nhiên, mạch lạc, không dùng dấu em-dash `—` / en-dash `–` trong văn xuôi, không dùng sáo ngữ AI, không lặp nhãn `Kiến thức nền (...):` hay khung callout màu 10/10 bài.
   - Đáp ứng tiêu chí **Background knowledge** bằng cách in đậm tên định lý, định luật, quy tắc, thuật toán ngay trong câu dẫn tự nhiên.
   - Diễn đạt lại đúng cách (tránh patchwriting), đặt trích dẫn nguyên văn trong ngoặc kép kèm nguồn chuẩn APA 7 / IEEE.
3. **Dọn sạch metadata & chạy kiểm tra trước xuất (`check_docx.py`)**:
   - Gọi `sanitize_docx_package(...)` sau `doc.save(...)` để xóa `docProps/custom.xml` (`ZOTERO_PREF`), `customXml/*`, tác giả mẫu cũ và font CJK fallback.
   - **Bắt buộc chạy [scripts/check_docx.py](scripts/check_docx.py) trước khi mở Word xuất PDF**:
     ```powershell
     python scripts\check_docx.py "<duong_dan.docx>" --strict
     ```
     *(Thêm `--profile-b` nếu dùng mẫu phiếu `SV000001.docx` có dấu `—` ở dòng 1 thông tin sinh viên.)* Xử lý triệt để mọi cảnh báo thiếu `w:eastAsia`, dấu `—`/`–`, sáo ngữ AI, heading nhảy cấp, caption gõ tĩnh, bảng thiếu `tblHeader`, đoạn trống liên tiếp hoặc placeholder sót trước khi sang Bước 4.

## Bước 4 — Xuất PDF chuẩn qua Microsoft Word COM

1. Đóng tiến trình `WINWORD` dư thừa nếu có, rồi chạy [scripts/export_pdf.py](scripts/export_pdf.py) cho **từng tệp một** (timeout ~120 giây, không để treo):
   ```powershell
   python -u scripts\export_pdf.py --docx "<duong_dan.docx>" --pdf "<duong_dan.pdf>" --author "<Ten Sinh Vien>" --title "<Tieu De Tai Lieu>" --subject "<Ma Mon>"
   ```
2. Script tự cập nhật `Fields`, `TablesOfFigures`, `TablesOfContents` 2 lượt `Repaginate`, ghi `Author`/`Title`, xuất PDF vector có bookmark (`IncludeDocProps=True`) và gọi lại `sanitize_docx_package(...)`. Sau khi xong, dọn tệp khóa `~$*` nếu còn sót.

## Bước 5 — Kiểm chứng trực quan, font/metadata và kiểm định AI/đạo văn

1. Chạy [scripts/audit_pdfs.py](scripts/audit_pdfs.py) trên PDF vừa xuất:
   ```powershell
   python scripts\audit_pdfs.py "<duong_dan.pdf>" --out "<thu_muc_png>" --strict
   ```
   Xác nhận: `BAD TOKENS: []`, `CJK FALLBACK FONTS: []`, `/Author` đã điền đúng, đủ Mục lục và Danh mục hình/bảng.
2. Mở xem trực tiếp bằng `read_file` các trang PNG trọng yếu: trang bìa, Lời cam đoan, Tóm tắt, Mục lục, Danh mục hình/bảng, trang mở đầu Chương 1, các bảng biểu (không bị xẻ dòng cuối), khung code/ảnh và trang Tài liệu tham khảo.
3. *(Khuyến nghị cho báo cáo/tiểu luận cuối kỳ)* Kiểm định đạo văn và nghi vấn AI bằng công cụ kiểm định đạo văn/AI nội bộ (nếu có) (`Overall AI < 22`, `Prose-Only AI < 25`, `PDF Forensic <= 10`).

## Bước 6 — Đối chiếu chéo Rubric lần cuối & bàn giao

1. Rà từng gạch đầu dòng trong [references/rubric_checklist.md](references/rubric_checklist.md) và mục bẫy mất điểm của loại tài liệu đã chọn ở Bước 1.
2. Báo cáo gọn bằng tiếng Việt kèm đường dẫn `file:///` bấm mở được cho cả `.pdf` và `.docx`, tóm tắt kết quả `check_docx.py` và `audit_pdfs.py`, đồng thời nhắc rõ các lưu ý nộp bài (đổi tên tệp đúng MSSV, chỉ nộp một ngôn ngữ, cả nhóm cùng nộp, kiểm tra tệp đính kèm như `self-evaluation` hoặc mã nguồn).
