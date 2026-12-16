---
name: academic-docx
description: Quy trình học thuật Thesis bao phủ đầy đủ 13 loại tài liệu Word (`.docx`) và PDF: khóa luận tốt nghiệp, tiểu luận lý luận/xã hội, case study kinh tế/quản trị/luật, báo cáo NCKH (IMRaD), tổng quan tài liệu hệ thống (PRISMA), báo cáo phân tích dữ liệu và hồi quy, báo cáo đồ án phần mềm/web/CSDL, báo cáo thực hành/lab, bài giải toán/STEM, bài thi mạng máy tính, báo cáo thực tập, tài liệu phát tay đi kèm slide và phiếu trả lời tự luận theo mẫu của khoa/trường hoặc phiếu tối giản (`SV000001.docx`). Tích hợp chấm điểm tin cậy đầu vào và lọc MMR, bộ luật bắt buộc cấp máy (`mandatory_rules.toml`), biên dịch LaTeX sang OMML, vẽ hình học 2D/3D nét đứt, động cơ hồi quy có kiểm định chéo và dự phòng, kho 40+ nguồn kiểm chứng ISBN/DOI (APA 7/IEEE), 6 mẫu báo cáo sẵn dùng, kiểm tra 12 nhóm (`check_docx.py`) và xuất PDF kèm kiểm chứng chéo DOCX-PDF.
---

# Thesis — Quy trình làm tiểu luận, báo cáo, phân tích dữ liệu & bài thi Word/PDF

Skill này chuẩn hóa toàn bộ quy trình 6 bước khép kín từ lúc tiếp nhận đề bài, chấm điểm tin cậy và lọc bằng chứng, định tuyến 13 loại tài liệu học thuật, kiểm chứng toán/hồi quy/nguồn trích dẫn, dựng `.docx` chuẩn hóa (LaTeX→OMML, hình học 2D/3D, chẩn đoán hồi quy, 6 mẫu báo cáo), kiểm định 12 nhóm bắt buộc đến khi xuất PDF an toàn và đối chiếu trực quan lần cuối.

## Bước 0 — Tiếp nhận, chấm điểm tin cậy & lọc bằng chứng (Confidence & Intake Gate)

1. **Chạy phân tích đầu vào có điểm tin cậy (`intake_confidence.py`)**: đọc đề bài, rubric và tài liệu tham chiếu (`.pdf`, `.docx`, `.txt`, `.md`) để nhận diện thể loại top-3, kiểm tổng điểm rubric (`sum(items) == declared_total`), phát hiện các trang chứa hình vẽ vector/ảnh có độ tin cậy text thấp (`< 0.45`) cần soi PNG bằng mắt, và lọc trích đoạn bằng chứng chống trùng lặp bằng thuật toán **MMR**. Xem chi tiết cơ chế 3 tầng (`AUTO_ACCEPT` / `NEEDS_CONFIRMATION` / `REJECT_OR_HOLD`) tại [references/confidence_gating.md](references/confidence_gating.md):
   ```powershell
   python scripts\intake_confidence.py "<de_bai.pdf>" --rubric "<rubric.pdf>" --query "<chu_de>" --budget-words 600
   ```
2. **Đọc cấu trúc tệp mẫu nếu người dùng cung cấp template (`.docx`, `.dotx`)**: chạy [scripts/inspect_docx.py](scripts/inspect_docx.py) để nắm chính xác khổ giấy, lề, font, bảng và style thực tế:
   ```powershell
   python scripts\inspect_docx.py "<duong_dan_mau.docx>"
   ```
3. **Bắt buộc xuất PNG và xem bằng mắt mọi hình vẽ trong đề** (đặc biệt mọi trang mà `intake_confidence.py` gắn cờ `diagram_pages_requiring_vision`: sơ đồ mạng, mạch điện, đồ thị giao thông, sơ đồ UML/ERD, bảng số liệu ảnh) bằng `fitz` (PyMuPDF) rồi đọc ảnh qua `read_file` — không dựa vào trích xuất text thuần cho cực nguồn `(+)/(-)`, chiều mũi tên hay tên cổng Router.
4. Trích xuất toàn bộ quy định bắt buộc:
   - Quy mô nhóm, quy tắc đặt tên tệp nộp (ví dụ `MSSV1_MSSV2.pdf`), định dạng bắt buộc (`.pdf` hay `.docx`), nơi nộp trên hệ thống nộp bài (LMS), yêu cầu kèm tệp `self-evaluation` hay mã nguồn.
   - Cấu trúc chương mục đề quy định và bảng ánh xạ `Tiêu chí Rubric -> Vị trí đáp ứng trong bài`.
5. Chỉ hỏi lại người dùng (ưu tiên `ask_question` có phương án `(Recommended)`) cho các mục rơi vào tầng `NEEDS_CONFIRMATION` hoặc lựa chọn ảnh hưởng lớn tới điểm số/quy định nộp bài.

## Bước 1 — Chọn loại tài liệu (13 thể loại), Hồ sơ định dạng & Luật bắt buộc

1. **Xác định đúng thể loại** từ kết quả `intake_confidence.py` và bảng định tuyến 13 loại tại [references/types/README.md](references/types/README.md), rồi **đọc tệp hướng dẫn chi tiết** của đúng loại đó:
   - Khóa luận / Luận văn tốt nghiệp: [references/types/thesis_capstone.md](references/types/thesis_capstone.md)
   - Tiểu luận lý luận/xã hội: [references/types/essay_tieu_luan.md](references/types/essay_tieu_luan.md)
   - Case Study Kinh tế / Quản trị / Luật: [references/types/case_study_econ_biz.md](references/types/case_study_econ_biz.md)
   - Báo cáo nghiên cứu / NCKH sinh viên (IMRaD): [references/types/research_report.md](references/types/research_report.md)
   - Tổng quan tài liệu hệ thống (PRISMA): [references/types/literature_review.md](references/types/literature_review.md)
   - Báo cáo phân tích dữ liệu, thống kê & hồi quy: [references/types/data_regression_report.md](references/types/data_regression_report.md)
   - Báo cáo đồ án phần mềm / Web / CSDL: [references/types/software_project_report.md](references/types/software_project_report.md)
   - Báo cáo thực hành / Phiếu Lab: [references/types/lab_report.md](references/types/lab_report.md)
   - Bài giải Toán / STEM: [references/types/math_stem_solutions.md](references/types/math_stem_solutions.md)
   - Bài thi & Lab Mạng máy tính: [references/types/network_exam.md](references/types/network_exam.md)
   - Báo cáo thực tập doanh nghiệp: [references/types/internship_report.md](references/types/internship_report.md)
   - Tài liệu phát tay đi kèm slide (1–2 trang): [references/types/presentation_handout.md](references/types/presentation_handout.md)
   - Phiếu trả lời bài thi tự luận / câu hỏi ngắn: [references/types/exam_answer_sheet.md](references/types/exam_answer_sheet.md)
2. **Đọc quy định học thuật bắt buộc cấp sâu**:
   - Cẩm nang quy định ISO 80000-2, APA 7 JARS, IEEE, truy vết SRS, PRISMA, bảo mật NDA và song ánh trích dẫn: [references/deep_regulations.md](references/deep_regulations.md).
   - Bảng luật máy đọc cho 13 thể loại (cổng `check_docx.py --genre`): [references/mandatory_rules.toml](references/mandatory_rules.toml).
3. **Chọn hồ sơ định dạng (Profile)**:
   - **Profile A — Báo cáo/tiểu luận chính thức theo mẫu của khoa/trường** → đọc [references/profile_formal_report.md](references/profile_formal_report.md).
   - **Profile B — Phiếu trả lời tối giản (`SV000001.docx`)** → đọc [references/profile_compact_answer.md](references/profile_compact_answer.md).
4. **Nạp bộ quy chuẩn viết & trích dẫn**:
   - Quy cách trích dẫn **APA 7 & IEEE**: [references/citation_guide.md](references/citation_guide.md).
   - Kỹ thuật viết Mở đầu, Kết luận, lập luận chặt và chống đạo văn: [references/writing_quality.md](references/writing_quality.md).

## Bước 2 — Kiểm chứng kỹ thuật, toán học, hồi quy & nguồn tài liệu TRƯỚC khi viết

1. **Tra cứu & xác minh nguồn nhanh từ kho 40+ nguồn chuẩn (`source_catalog.py`)**: ưu tiên tra cứu trước trong [references/quick_sources.toml](references/quick_sources.toml) qua [scripts/source_catalog.py](scripts/source_catalog.py) (đã kiểm tra toán học ISBN-10/ISBN-13 và xuất chuẩn APA 7 / IEEE tương thích `add_reference_list`), bổ sung tra cứu `search_web` cho số liệu thời sự hoặc nguồn chuyên ngành — **tuyệt đối không bịa nguồn hay bịa số liệu**:
   ```powershell
   python scripts\source_catalog.py --query "linear regression" --style apa7 --limit 5
   ```
2. **Kiểm chứng toán học, hồi quy & hệ phương trình tuyến tính**:
   - Với hồi quy tuyến tính / đa thức / đa biến: chạy [scripts/regression_engine.py](scripts/regression_engine.py) (`fit_regression`, `compare_regression_models`, `plot_regression_diagnostics`) để có nghiệm SVD + phân số chính xác `fractions.Fraction`, chẩn đoán Shapiro-Wilk/Durbin-Watson/Breusch-Pagan/Cook's D/VIF, kiểm định chéo LOOCV (Hat-matrix) & K-Fold, và tự động kích hoạt dự phòng Huber/RANSAC/Ridge khi dữ liệu có ngoại lai hoặc đa cộng tuyến. Đọc hướng dẫn diễn giải tại [references/regression_and_resilience.md](references/regression_and_resilience.md).
   - Xác minh chéo độc lập kết quả tính toán qua `CrossVerifier` trong [scripts/resilience.py](scripts/resilience.py) (`verify_linear_system`, `verify_regression_fit`, `verify_matrix_decomposition`). Lưu ý `sympy`, `statsmodels`, `yaml`, `pytest` không cài sẵn trên môi trường chuẩn; luôn dùng `numpy`, `scipy`, `sklearn`, `fractions`, `tomllib`, `unittest`.
3. **Biên dịch công thức & dựng hình học kỹ thuật**:
   - Kiểm tra công thức LaTeX→OMML qua [scripts/latex_omml.py](scripts/latex_omml.py) và `validate_omml_tree(...)` để bảo đảm 0 thẻ `<m:e>` rỗng.
   - Dựng hình hình học Euclid 2D (tự động đẩy nhãn đỉnh chống chồng chữ) và hình học không gian 3D (tự động vẽ cạnh khuất nét đứt, góc vuông phối cảnh) bằng [scripts/geometry_plots.py](scripts/geometry_plots.py). Đọc cẩm nang cú pháp tại [references/latex_and_geometry.md](references/latex_and_geometry.md).

## Bước 3 — Dựng tệp `.docx` chuẩn hóa, sạch vết AI & chạy cổng kiểm định 12 nhóm

1. **Dùng thư viện dựng DOCX & 6 mẫu báo cáo khởi tạo nhanh**:
   - Thư viện bố cục tại [scripts/docx_helpers.py](scripts/docx_helpers.py): giữ nguyên toàn bộ hàm lõi (`set_page_margins`, `add_heading_numbered`, `add_toc_field`, `add_bullets`, `add_code_block`, `add_figure`, `add_table_from_rows`, `add_reference_list`) và các hàm mở rộng (`add_latex_equation`, `add_prose_with_inline_latex`, `add_regression_report_block`).
   - Công thức Word Equation OMML cấp thấp và `sanitize_docx_package` tại [scripts/omml_builder.py](scripts/omml_builder.py).
   - Khởi tạo nhanh từ 6 mẫu chuẩn (`formal_report`, `essay`, `research_imrad`, `data_regression_report`, `lab_sheet`, `compact_exam`) bằng [scripts/templates_gallery.py](scripts/templates_gallery.py):
     ```powershell
     python scripts\templates_gallery.py --list
     python scripts\templates_gallery.py --blueprint data_regression_report --out "<bao_cao.docx>" --title "<Tieu de>" --author "<Ten sinh vien>"
     ```
   - Tham khảo thêm các ví dụ tại [scripts/examples/formal_report_vn/](scripts/examples/formal_report_vn/), [scripts/examples/essay_example.py](scripts/examples/essay_example.py), [scripts/examples/compact_answer_example.py](scripts/examples/compact_answer_example.py) và tránh bẫy kỹ thuật tại [references/pitfalls.md](references/pitfalls.md).
2. **Áp dụng nghiêm ngặt [references/style_de_ai.md](references/style_de_ai.md) và [references/writing_quality.md](references/writing_quality.md)**:
   - Giọng văn học thuật tự nhiên, không dùng em-dash `—` / en-dash `–` trong văn xuôi, không dùng sáo ngữ AI, không để lọt toán tử lập trình thô (`!=`, `>=`, `<=`, `->`) ngoài bảng mã nguồn `Consolas` và công thức OMML.
   - Đáp ứng tiêu chí kiến thức nền bằng cách in đậm tên định lý, định luật, quy tắc, thuật toán ngay trong câu dẫn tự nhiên.
   - Đặt Caption `Bảng`/`Table` ngay trên bảng kèm `keep_with_next`, đặt Caption `Hình`/`Figure` ngay dưới ảnh/khung ảnh có `keep_with_next`, bảo đảm trích dẫn thân bài song ánh 1-1 với Tài liệu tham khảo.
3. **Dọn sạch metadata & bắt buộc chạy cổng kiểm định 12 nhóm ([scripts/check_docx.py](scripts/check_docx.py))**:
   - Gọi `sanitize_docx_package(...)` ngay sau `doc.save(...)`.
   - Chạy kiểm tra kèm `--genre <genre_id> --strict` trước khi xuất PDF:
     ```powershell
     python scripts\check_docx.py "<duong_dan.docx>" --genre "<genre_id>" --strict
     ```
     *(Thêm `--profile-b` nếu dùng mẫu phiếu `SV000001.docx` có dấu `—` ở dòng 1 thông tin sinh viên.)* Phải đạt `CLEAN (0 issues)` trên toàn bộ 12 nhóm kiểm tra (font `w:eastAsia`, em/en-dash, sáo ngữ AI, phân cấp Heading, Caption động, `tblHeader`, đoạn trống liên tiếp, placeholder sót, song ánh trích dẫn, vị trí Caption, Heading mồ côi & toán tử thô, cổng luật bắt buộc theo thể loại bao gồm quét NDA và chỉ số APA JARS) trước khi sang Bước 4.

## Bước 4 — Xuất PDF chuẩn qua Word COM có bảo vệ phục hồi & kiểm chứng chéo

1. Đóng tiến trình `WINWORD` dư thừa nếu có, rồi chạy [scripts/export_pdf.py](scripts/export_pdf.py) cho **từng tệp một** kèm `--verify-pdf`:
   ```powershell
   python -u scripts\export_pdf.py --docx "<duong_dan.docx>" --pdf "<duong_dan.pdf>" --author "<Ten Sinh Vien>" --title "<Tieu De Tai Lieu>" --subject "<Ma Mon>" --verify-pdf
   ```
2. Script bọc thao tác Word COM bằng `resilience.atomic_docx_operation` (sao lưu, tự rollback khi lỗi, ghi dự phòng `_Updated.docx` khi tệp đang mở) và `resilience.safe_word_com_call` (chống `RPC_E_CALL_REJECTED`, giới hạn timeout, dọn tệp khóa `~$*`), cập nhật trường động 2 lượt `Repaginate`, gọi `sanitize_docx_package(...)`, và chạy `CrossVerifier.verify_docx_vs_pdf(...)` ngay sau khi xuất.

## Bước 5 — Kiểm chứng trực quan, font/metadata và kiểm định AI/đạo văn

1. Chạy [scripts/audit_pdfs.py](scripts/audit_pdfs.py) trên PDF vừa xuất để xuất PNG toàn trang và kiểm tra lần hai:
   ```powershell
   python scripts\audit_pdfs.py "<duong_dan.pdf>" --out "<thu_muc_png>" --strict
   ```
   Xác nhận: `BAD TOKENS: []`, `CJK FALLBACK FONTS: []`, `/Author` khớp tên sinh viên, đủ Mục lục và Danh mục hình/bảng.
2. Mở xem trực tiếp bằng `read_file` các trang PNG trọng yếu: trang bìa, Tóm tắt, Mục lục, Danh mục hình/bảng, trang mở đầu Chương 1, các bảng biểu, công thức OMML, biểu đồ hồi quy/hình học, khung code và trang Tài liệu tham khảo.
3. *(Khuyến nghị cho báo cáo/tiểu luận cuối kỳ)* Kiểm định đạo văn và nghi vấn AI bằng công cụ nội bộ nếu có (`Overall AI < 22`, `Prose-Only AI < 25`, `PDF Forensic <= 10`).
4. **Kiểm định hồi quy đa tầng & theo dõi độ ổn định hệ thống (Evaluation Lab)**: khi cần kiểm tra độ ổn định đa lần thử, kiểm thử 8 chế độ stress hồi quy hoặc so sánh thoái lui với baseline, đọc hướng dẫn tại [references/evaluation_lab.md](references/evaluation_lab.md), chạy CLI benchmark bằng [scripts/eval_lab/cli.py](scripts/eval_lab/cli.py) hoặc mở giao diện Workbench 4 tab qua [scripts/eval_lab/server.py](scripts/eval_lab/server.py) (`http://127.0.0.1:8788`).

## Bước 6 — Đối chiếu chéo Rubric lần cuối & bàn giao

1. Rà từng gạch đầu dòng trong [references/rubric_checklist.md](references/rubric_checklist.md) và mục bẫy mất điểm của đúng thể loại đã chọn ở Bước 1.
2. Báo cáo gọn bằng tiếng Việt kèm đường dẫn `file:///` bấm mở được cho cả `.pdf` và `.docx`, tóm tắt kết quả `intake_confidence.py`, `check_docx.py` (12 nhóm), `export_pdf.py --verify-pdf` và `audit_pdfs.py`, đồng thời nhắc rõ các lưu ý nộp bài lên hệ thống nộp bài (LMS).
