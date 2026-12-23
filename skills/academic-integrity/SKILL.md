---
name: academic-integrity
description: Kiểm định đạo văn học thuật 7 tầng (trừ sạch biểu mẫu/đề bài qua Whitelist, MOSS Winnowing, MinHash LSH, Seed-and-Extend truy vết đoạn trùng, TF-IDF đa phân giải, cấu trúc Needleman-Wunsch và đồng cấu khái niệm Anh-Việt), quét văn phong AI / văn dịch tiếng Việt hai thấu kính, giám định pháp y tệp Word/PDF, phát hiện gian lận chữ ẩn/homoglyph và hướng dẫn biên tập lại tiếng Việt tự nhiên bảo toàn 100% sự thật. Kích hoạt khi người dùng yêu cầu check đạo văn, kiểm tra văn AI, so sánh độ trùng lặp giữa các file hoặc cả thư mục, kiểm tra pháp y metadata hay làm mượt câu văn tiếng Việt bị mùi AI.
---

# Academic Integrity — Kiểm định Đạo văn 7 Tầng, Quét Văn AI & Làm mượt Tiếng Việt

Skill này giúp kiểm tra minh bạch độ trùng lặp, dấu vết văn phong AI / văn dịch tiếng Việt và bằng chứng pháp y của tài liệu `.docx`, `.dotx`, `.pdf`, `.md`, `.txt`, đồng thời hỗ trợ biên tập lại cho mạch lạc, tự nhiên.

> **Cam kết Liêm chính Học thuật:**
> - Công cụ này **KHÔNG** phải công cụ lách kiểm tra hay gian lận. Tuyệt đối không dùng thủ thuật chữ trắng, cỡ chữ siêu nhỏ, ký tự độ rộng bằng không hay thay ký tự Cyrillic — ngược lại, công cụ chủ động **phát hiện và báo động** các hành vi đó.
> - Khi biên tập làm tự nhiên câu chữ tiếng Việt/tiếng Anh, bắt buộc giữ nguyên 100% số liệu, công thức, tên riêng, trích dẫn nguồn và nghĩa phủ định.

## Bước 1 — Chạy Động cơ Kiểm định (`scripts/integrity/cli.py`)

Chọn đúng lệnh theo tình huống của người dùng:

1. **Kiểm tra đơn tệp (văn phong AI, văn dịch tiếng Việt, pháp y Word/PDF, gian lận chữ ẩn)**:
   ```powershell
   python ..\academic-docx\scripts\integrity\cli.py --target "<bai_lam.docx_hoac_pdf>" --md-out "<bao_cao_integrity.md>" --json-out "<bao_cao_integrity.json>"
   ```
2. **Đối chiếu đạo văn 1-nhiều có trừ khung đề bài / biểu mẫu chuẩn (Whitelist)**:
   ```powershell
   python ..\academic-docx\scripts\integrity\cli.py --target "<bai_nop.pdf>" --compare "<bai_tham_khao_1.pdf>" "<bai_tham_khao_2.docx>" --whitelist "<de_bai.pdf>" "<mau_bao_cao.docx>" --md-out "<bao_cao_dao_van.md>"
   ```
3. **Quét trùng lặp chéo cả thư mục bài nộp (dùng sàng lọc MinHash + LSH)**:
   ```powershell
   python ..\academic-docx\scripts\integrity\cli.py --corpus-dir "<thu_muc_bai_nop>" --whitelist "<thu_muc_mau_de>" --md-out "<bao_cao_lop.md>" --json-out "<bao_cao_lop.json>"
   ```

## Bước 2 — Diễn giải Minh bạch Kết quả Hai Thấu kính & 7 Tầng

Luôn báo cáo tách bạch để tránh hiểu nhầm hoặc kết tội oan:

1. **Hai thấu kính điểm AI (Dual-Lens)**:
   - `prose_only_ai_score` (`0..100`): đo thuần túy trên văn xuôi đã tách công thức toán/bảng/code (gồm Burstiness nhịp câu, độ phẳng Surprisal N-gram trên cửa sổ 400 từ, sáo ngữ LLM, văn dịch tiếng Việt, và nhịp trình bày). Ngưỡng tốt: `< 22` (`low`).
   - `forensic_file_ai_score` (`0..100`): bằng chứng cấp tệp nguồn (`w:rsidR`, `TotalTime`, rác `customXml` trên `.docx`; hoặc `/Info`, font CJK fallback, 3 tín hiệu trang trên `.pdf`). Ngưỡng tốt: `<= 10`.
   - `evasion_alerts`: phải bằng `0`. Nếu phát hiện chữ trắng, chữ `<= 2pt`, zero-width hoặc homoglyph Cyrillic, báo đỏ ngay để xử lý dứt điểm.
2. **7 tầng đạo văn**:
   - Phân biệt rõ **Raw 5-gram** (trùng cả đề bài/lời cam đoan) với **Net 5-gram** (sau khi trừ `--whitelist`), **MOSS Winnowing**, **Seed-and-Extend** (chỉ đích danh từng đoạn trùng khớp nhiều từ), **TF-IDF**, **Needleman-Wunsch cấu trúc** và **Đồng cấu khái niệm Anh ↔ Việt** (phát hiện trường hợp dịch thẳng bài tiếng Anh sang tiếng Việt).
   - Nhắc rõ giới hạn khách quan: điểm văn phong AI là tín hiệu chẩn đoán hỗ trợ cải thiện chất lượng viết, không phải bằng chứng tuyệt đối về nguồn gốc tác giả.

## Bước 3 — Khử Văn dịch & Làm mượt Văn phong Học thuật (Khi người dùng yêu cầu sửa bài)

1. Mở đọc bảng chuyển đổi và quy tắc bảo toàn sự thật tại [../academic-docx/references/vietnamese_humanizer_guide.md](../academic-docx/references/vietnamese_humanizer_guide.md) và [../academic-docx/references/style_de_ai.md](../academic-docx/references/style_de_ai.md).
2. Xử lý lần lượt từng mục trong `flagged_passages` do `cli.py` chỉ ra:
   - Thay câu mở bài sáo rỗng, khung dịch *"Không chỉ ... mà còn ..."*, câu bị động *"được thực hiện bởi"*, dấu em-dash `—` và tường bullet `**Nhãn:**` thành văn xuôi học thuật mạch lạc.
   - Giữ đa dạng độ dài câu tự nhiên, dùng đúng bậc khẳng định (*Claim-Strength Ladder*), không sửa sai số liệu, công thức hay tên định lý.
   - Nếu có tệp bài cũ của người dùng, chạy thêm [../academic-docx/scripts/style_calibration.py](../academic-docx/scripts/style_calibration.py) (`--samples ... --compare-draft ...`) để bản sửa tiệm cận giọng văn thật của tác giả.
3. Sau khi sửa xong (đặc biệt trên `.docx`), chạy lại `sanitize_docx_package(...)`, kiểm định 15 cổng [../academic-docx/scripts/check_docx.py](../academic-docx/scripts/check_docx.py) và chạy lại `integrity/cli.py` để xác nhận điểm cải thiện rõ rệt trước khi bàn giao.
