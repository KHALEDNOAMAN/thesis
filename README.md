# Thesis

Plugin học thuật toàn diện cho quy trình soạn thảo, phân tích dữ liệu, kiểm chứng kỹ thuật/toán học, dựng hình học 2D/3D, biên dịch LaTeX→OMML, quản lý trích dẫn APA 7 / IEEE và xuất PDF vector chuẩn hóa cho **13 loại tài liệu học thuật** theo mẫu chính thức của khoa/trường (Profile A) hoặc phiếu bài làm tối giản `SV000001.docx` (Profile B).

## Tính năng chính

- **13 loại tài liệu học thuật** kèm bộ luật bắt buộc cấp máy (`mandatory_rules.toml`) và cẩm nang chuẩn quốc tế (`deep_regulations.md`: ISO 80000-2, APA 7 JARS, IEEE, SRS traceability, PRISMA, NDA).
- **Cổng chấm điểm tin cậy & lọc bằng chứng MMR** (`intake_confidence.py`): gộp tín hiệu bằng log-odds Bayesian, phân 3 tầng `AUTO_ACCEPT` / `NEEDS_CONFIRMATION` / `REJECT_OR_HOLD`, kiểm tổng điểm rubric và phát hiện trang có hình vẽ cần soi PNG bằng mắt.
- **Biên dịch LaTeX → Word Equation OMML** (`latex_omml.py`) + **Động cơ Hình học 2D/3D** (`geometry_plots.py`: tự đẩy nhãn đỉnh 2D, tự phát hiện cạnh khuất nét đứt 3D và fallback TikZ).
- **Động cơ Hồi quy & Phục hồi lỗi** (`regression_engine.py`, `resilience.py`): OLS ổn định SVD, bước giải phân số chính xác `Fraction`, chẩn đoán Shapiro-Wilk/Durbin-Watson/Breusch-Pagan/Cook's D/VIF, kiểm định chéo LOOCV (Hat-matrix) & K-Fold, dự phòng tự động Huber/RANSAC/Ridge, `atomic_docx_operation`, `safe_word_com_call` và `CrossVerifier`.
- **Kho 40+ nguồn tra cứu nhanh đã kiểm chứng ISBN/DOI** (`quick_sources.toml`, `source_catalog.py`) + **6 mẫu báo cáo chuẩn hóa** (`templates_gallery.py`) vượt qua bộ kiểm định **12 nhóm** của `check_docx.py --genre <id> --strict` với 0 lỗi.
- **Phòng thí nghiệm kiểm định đa tầng & Workbench trực quan** ([evaluation_lab.md](skills/academic-docx/references/evaluation_lab.md), [eval_lab/cli.py](skills/academic-docx/scripts/eval_lab/cli.py), [eval_lab/server.py](skills/academic-docx/scripts/eval_lab/server.py)): tự khám phá mẫu tài liệu an toàn, giả lập người dùng đa lần thử, chấm 100 điểm trên 6 trục, chạy 8 chế độ stress hồi quy, phát hiện thoái lui baseline và xem tương tác trên giao diện 4 tab ngoại tuyến (`http://127.0.0.1:8788`).

## Thành phần đi kèm

- **[rules/AGENTS.md](rules/AGENTS.md)**: Quy tắc an toàn luôn bật khi thao tác Word/PDF trên Windows (bảo vệ tệp gốc, xử lý file đang mở bằng `_Updated.docx`, đóng tiến trình `WINWORD` treo, cú pháp PowerShell 5.1).
- **[skills/academic-docx/SKILL.md](skills/academic-docx/SKILL.md)**: Quy trình 6 bước khép kín từ tiếp nhận có điểm tin cậy, định tuyến 13 thể loại, kiểm chứng toán/hồi quy/nguồn, dựng `.docx` và kiểm định 12 nhóm đến xuất PDF kèm đối chiếu chéo và soi trực quan PNG.
- **`skills/academic-docx/references/`**:
  - [types/README.md](skills/academic-docx/references/types/README.md) và 13 tệp phân loại chuyên sâu:
    - [types/thesis_capstone.md](skills/academic-docx/references/types/thesis_capstone.md) (Khóa luận / Luận văn tốt nghiệp)
    - [types/essay_tieu_luan.md](skills/academic-docx/references/types/essay_tieu_luan.md) (Tiểu luận lý luận chính trị & khoa học xã hội)
    - [types/case_study_econ_biz.md](skills/academic-docx/references/types/case_study_econ_biz.md) (Báo cáo Case Study Kinh tế / Quản trị / Luật)
    - [types/research_report.md](skills/academic-docx/references/types/research_report.md) (Báo cáo nghiên cứu khoa học / NCKH chuẩn IMRaD)
    - [types/literature_review.md](skills/academic-docx/references/types/literature_review.md) (Tổng quan tài liệu hệ thống chuẩn PRISMA)
    - [types/data_regression_report.md](skills/academic-docx/references/types/data_regression_report.md) (Báo cáo phân tích dữ liệu, thống kê & hồi quy)
    - [types/software_project_report.md](skills/academic-docx/references/types/software_project_report.md) (Báo cáo đồ án phần mềm / Web / Mobile / CSDL)
    - [types/lab_report.md](skills/academic-docx/references/types/lab_report.md) (Báo cáo thực hành / Phiếu nộp bài Lab)
    - [types/math_stem_solutions.md](skills/academic-docx/references/types/math_stem_solutions.md) (Bài giải Toán & STEM)
    - [types/network_exam.md](skills/academic-docx/references/types/network_exam.md) (Bài thi & Lab Mạng máy tính: FLSM/VLSM, RIPv2/EIGRP/OSPF, VLAN, ACL)
    - [types/internship_report.md](skills/academic-docx/references/types/internship_report.md) (Báo cáo thực tập doanh nghiệp / tốt nghiệp)
    - [types/presentation_handout.md](skills/academic-docx/references/types/presentation_handout.md) (Tài liệu phát tay đi kèm slide 1–2 trang)
    - [types/exam_answer_sheet.md](skills/academic-docx/references/types/exam_answer_sheet.md) (Phiếu trả lời bài thi tự luận / kiểm tra viết ngắn)
  - Quy chuẩn lõi: [mandatory_rules.toml](skills/academic-docx/references/mandatory_rules.toml), [deep_regulations.md](skills/academic-docx/references/deep_regulations.md), [confidence_gating.md](skills/academic-docx/references/confidence_gating.md), [latex_and_geometry.md](skills/academic-docx/references/latex_and_geometry.md), [regression_and_resilience.md](skills/academic-docx/references/regression_and_resilience.md), [evaluation_lab.md](skills/academic-docx/references/evaluation_lab.md), [quick_sources.toml](skills/academic-docx/references/quick_sources.toml).
  - Hồ sơ định dạng & chất lượng viết: [profile_formal_report.md](skills/academic-docx/references/profile_formal_report.md), [profile_compact_answer.md](skills/academic-docx/references/profile_compact_answer.md), [citation_guide.md](skills/academic-docx/references/citation_guide.md), [writing_quality.md](skills/academic-docx/references/writing_quality.md), [style_de_ai.md](skills/academic-docx/references/style_de_ai.md), [rubric_checklist.md](skills/academic-docx/references/rubric_checklist.md), [pitfalls.md](skills/academic-docx/references/pitfalls.md).
- **`skills/academic-docx/scripts/`**:
  - [intake_confidence.py](skills/academic-docx/scripts/intake_confidence.py): Phân tích đề & rubric có điểm tin cậy log-odds, kiểm tổng điểm, cảnh báo hình vẽ và lọc bằng chứng MMR.
  - [source_catalog.py](skills/academic-docx/scripts/source_catalog.py): Tra cứu, kiểm định toán học ISBN-10/ISBN-13 và xuất trích dẫn APA 7 / IEEE từ `quick_sources.toml`.
  - [latex_omml.py](skills/academic-docx/scripts/latex_omml.py): Trình biên dịch LaTeX → Word Equation OMML chuẩn ECMA-376 kèm `validate_omml_tree`.
  - [geometry_plots.py](skills/academic-docx/scripts/geometry_plots.py): Động cơ vẽ hình học 2D (đẩy nhãn đỉnh tự động) và 3D (cạnh khuất nét đứt, góc vuông phối cảnh) độ phân giải 300 DPI.
  - [regression_engine.py](skills/academic-docx/scripts/regression_engine.py): Hồi quy OLS/đa thức/đa biến, nghiệm phân số chính xác, chẩn đoán đầy đủ, LOOCV/K-Fold CV, dự phòng Huber/RANSAC/Ridge và đồ thị 95% CI/PI.
  - [resilience.py](skills/academic-docx/scripts/resilience.py): `retry_with_backoff`, `atomic_docx_operation`, `safe_word_com_call` và `CrossVerifier` (kiểm chứng chéo đại số, hồi quy và DOCX↔PDF).
  - [docx_helpers.py](skills/academic-docx/scripts/docx_helpers.py): Thư viện dựng `.docx` dùng chung tích hợp `add_latex_equation`, `add_prose_with_inline_latex` và `add_regression_report_block`.
  - [omml_builder.py](skills/academic-docx/scripts/omml_builder.py): Dựng phần tử OMML nền tảng, caption động (`STYLEREF` + `SEQ`) và `sanitize_docx_package`.
  - [templates_gallery.py](skills/academic-docx/scripts/templates_gallery.py): CLI & API sinh 6 mẫu báo cáo thường dùng (`formal_report`, `essay`, `research_imrad`, `data_regression_report`, `lab_sheet`, `compact_exam`).
  - [check_docx.py](skills/academic-docx/scripts/check_docx.py): Bộ kiểm định `.docx` gồm 12 nhóm (bổ sung song ánh trích dẫn, vị trí Caption, Heading mồ côi/toán tử thô và cổng luật `--genre`).
  - [export_pdf.py](skills/academic-docx/scripts/export_pdf.py): Xuất PDF vector qua Microsoft Word COM có bảo vệ `resilience` và cờ `--verify-pdf`.
  - [audit_pdfs.py](skills/academic-docx/scripts/audit_pdfs.py) & [inspect_docx.py](skills/academic-docx/scripts/inspect_docx.py): Kiểm tra `/Author`, font CJK fallback, xuất PNG từng trang và soi cấu trúc XML của file mẫu.
  - [eval_lab/cli.py](skills/academic-docx/scripts/eval_lab/cli.py) & [eval_lab/server.py](skills/academic-docx/scripts/eval_lab/server.py): Bộ kiểm định đa tầng (5 bước, 6 trục 100 điểm, 8 chế độ stress hồi quy, giả lập đa lần thử, xuất `summary.json`/`BENCHMARK_REPORT.md`/biểu đồ PNG/`dashboard.html`) và máy chủ Workbench 4 tab cục bộ.
  - `examples/` & `tests/`: Bộ ví dụ tham chiếu và bộ kiểm thử `unittest` tự động cho toàn bộ hệ sinh thái.

## Cách sử dụng nhanh

```powershell
# 1. Phân tích đề & rubric với điểm tin cậy và lọc MMR
python skills\academic-docx\scripts\intake_confidence.py "<de_bai.pdf>" --rubric "<rubric.pdf>"

# 2. Tra cứu nguồn học thuật đã xác minh ISBN/DOI
python skills\academic-docx\scripts\source_catalog.py --query "linear regression" --style apa7

# 3. Sinh nhanh một trong 6 mẫu báo cáo chuẩn hóa
python skills\academic-docx\scripts\templates_gallery.py --list
python skills\academic-docx\scripts\templates_gallery.py --blueprint data_regression_report --out ".\out\bao_cao.docx"

# 4. Kiểm định 12 nhóm bắt buộc theo thể loại
python skills\academic-docx\scripts\check_docx.py ".\out\bao_cao.docx" --genre data_regression_report --strict

# 5. Xuất PDF chuẩn và đối chiếu chéo DOCX <-> PDF
python -u skills\academic-docx\scripts\export_pdf.py --docx ".\out\bao_cao.docx" --pdf ".\out\bao_cao.pdf" --author "Nguyễn Văn A" --title "Báo cáo phân tích dữ liệu" --verify-pdf

# 6. Chạy kiểm định đa tầng & đối chiếu hồi quy (CLI benchmark)
python skills\academic-docx\scripts\eval_lab\cli.py --trials 5 --out-dir ".\output\eval_runs\latest"

# 7. Mở giao diện Workbench kiểm định & hồi quy tại http://127.0.0.1:8788
python skills\academic-docx\scripts\eval_lab\server.py --host 127.0.0.1 --port 8788 --run-dir ".\output\eval_runs\latest"
```

Hoặc gửi trực tiếp đề bài, rubric, tập dữ liệu hay tệp mẫu và yêu cầu:
- *"Viết báo cáo đồ án, tiểu luận hoặc khóa luận chuẩn 13 loại học thuật với LaTeX-OMML, kiểm định 12 nhóm và xuất PDF sạch vết AI"*
- *"Phân tích dữ liệu hồi quy tuyến tính kèm kiểm định chéo LOOCV/K-Fold, vẽ biểu đồ 95% CI/PI và hình minh họa 2D/3D chuẩn khoa/trường"*
- *"Chấm điểm tin cậy đề bài và rubric, kiểm tra trích dẫn APA 7/IEEE song ánh, xóa vết AI và đối chiếu chéo DOCX-PDF"*
