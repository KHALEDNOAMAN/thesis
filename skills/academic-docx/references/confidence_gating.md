# Mô hình Điểm Tin Cậy (Confidence) & Điều Khiển Chọn Lọc Thông Tin (Selective Information Gating)

Tài liệu này mô tả chuẩn kỹ thuật của **Bước 0** trong quy trình `academic-docx`, giúp đánh giá định lượng độ tin cậy của mọi thông tin trích xuất từ đề bài, rubric và tệp mẫu trước khi soạn thảo. Mục tiêu là tự động chấp nhận thông tin chắc chắn, chặn số liệu hoặc trích dẫn chưa kiểm chứng, phát hiện sớm sai lệch tổng điểm rubric, bắt buộc soi PNG ở các trang có hình vẽ và lọc đúng phần bằng chứng tinh gọn trong ngân sách từ.

---

## 1. Mô hình gộp điểm tin cậy Bayesian Log-Odds

Thay vì gán nhãn cảm tính hoặc lấy trung bình cộng tuyến tính dễ bị méo ở hai đầu biên, hệ thống dùng phép gộp **Bayesian Log-Odds** (`combine_evidence_scores`) dưới giả định tiên nghiệm trung tính ($P_0 = 0.5$, tức $\operatorname{logit}(0.5) = 0$):

$$\operatorname{logit}(p_k) = \ln\left(\frac{p_k}{1 - p_k}\right), \qquad L = \sum_{k=1}^{m} w_k \operatorname{logit}(p_k), \qquad P = \sigma(L) = \frac{1}{1 + e^{-L}}$$

### Nguyên tắc ổn định số học
- Mọi xác suất đầu vào $p_k$ được cắt biên trong đoạn $[10^{-6},\, 1 - 10^{-6}]$ để tránh $\ln(0)$ hoặc chia cho $0$.
- Tổng log-odds $L$ được giới hạn trong đoạn $[-35,\, 35]$ trước khi tính hàm sigmoid $\sigma(L)$ nhằm tránh tràn số ở `math.exp`.
- Tín hiệu có $p_k > 0.5$ cộng bằng chứng dương (tăng độ tin cậy tiệm cận $1$); tín hiệu có $p_k < 0.5$ trừ trực tiếp log-odds (phạt mâu thuẫn, text nhiễu, lệch checksum).

### Thang độ tin cậy cơ sở theo loại nguồn

| Loại nguồn trích xuất | Độ tin cậy cơ sở ($p_{\text{src}}$) | Ý nghĩa thực tế |
| --- | :---: | --- |
| XML / bảng trong `.docx` (`docx_xml_table`) | `0.98` | Đọc trực tiếp từ cấu trúc XML (khổ giấy, lề, ô bảng rubric) nên hầu như không sai lệch |
| Nội dung đoạn văn `.docx` (`docx_xml`) | `0.96` | Đọc trực tiếp từ `word/document.xml`, bảo toàn chữ tiếng Việt và ký hiệu |
| PDF số rõ / bảng `pdfplumber` (`pdf_digital`, `pdf_table`) | `0.90` | Văn bản vector sắc nét, có lớp chữ thực |
| Văn bản thuần `.txt` / `.md` (`plain_text`) | `0.88` | Không có siêu dữ liệu trang in nhưng chữ rõ ràng |
| Văn bản nhiễu / OCR vỡ dòng (`noisy_text`) | `0.55` | Có ký tự lỗi mã hóa, tỷ lệ chữ thấp hoặc dòng bị xé vụn |
| Nhãn gần hình vẽ / trang có sơ đồ (`diagram_label`) | `0.25` | Trích text trên trang đồ họa rất dễ sai cực `(+)/(-)`, chiều mũi tên hoặc cổng mạng |

### Cơ chế thưởng đối chiếu chéo & phạt mâu thuẫn
- **Thưởng đối chiếu chéo**: Khi hai tệp độc lập (ví dụ đề bài và tệp rubric hoặc mẫu `.docx`) thống nhất cùng thông số định dạng hoặc cùng bảng điểm, hệ thống cộng thêm tín hiệu dương ($p > 0.80$) vào log-odds.
- **Phạt mâu thuẫn**: Khi phát hiện hai nguồn ghi khác nhau (ví dụ đề ghi `Times New Roman 13pt` nhưng mẫu `.docx` dùng `Calibri 11pt`) hoặc tổng điểm rubric bị lệch, hệ thống trừ mạnh log-odds ($p \approx 0.10\text{--}0.15$) và ép hạ trường đó về tầng `NEEDS_CONFIRMATION`.

---

## 2. Quy trình chọn lọc 3 tầng (`InformationGate`)

Lớp `InformationGate(auto_threshold=0.85, confirm_threshold=0.55)` chia toàn bộ thông tin và mệnh đề vào 3 tầng xử lý rạch ròi:

| Tầng (`tier`) | Điều kiện ngưỡng | Hành động bắt buộc |
| --- | --- | --- |
| `AUTO_ACCEPT` | `confidence >= 0.85` **và** không vi phạm cờ chưa xác minh | Đưa trực tiếp vào cấu hình sinh bài hoặc dàn ý mà không cần làm phiền người dùng |
| `NEEDS_CONFIRMATION` | `0.55 <= confidence < 0.85`, **hoặc** có mâu thuẫn / lệch tổng điểm, **hoặc** mệnh đề số liệu/trích dẫn chưa xác minh nguồn | Sinh câu hỏi ngắn gọn trong `confirmation_questions` để người dùng xác nhận trước khi viết |
| `REJECT_OR_HOLD` | `confidence < 0.55` | Tạm giữ hoặc loại bỏ khỏi ngữ cảnh sinh bài; không hỏi lan man nhưng buộc xử lý bổ sung nếu là trang sơ đồ (`< 0.45`) |

### Quy tắc chặn cứng chống bịa số liệu và trích dẫn (`filter_claims`)
Hàm `InformationGate.filter_claims(claims)` áp dụng khóa cứng an toàn:
1. Bất kỳ mệnh đề nào chứa **số liệu định lượng** (`%`, `RMSE`, `p-value`, đơn vị đo, thống kê) hoặc **trích dẫn** (`(Tác giả, 2021)`, `[1]`, `DOI`, văn bản pháp luật) nhưng chưa có xác minh nguồn (`verified_source=False`, `unverified_external=True`, thiếu `source`/`provenance`, hoặc chứa dấu hiệu `[citation needed]` / `chưa kiểm chứng`) **tuyệt đối không được lọt vào danh sách `accepted`**, kể cả khi `confidence = 0.99`.
2. Các mệnh đề bị chặn này được hạ xuống `needs_confirmation` (nếu `confidence >= confirm_threshold`) hoặc `rejected` (nếu `confidence < confirm_threshold`), đồng thời ghi rõ cờ `blocked_from_auto_accept = True` và lý do trong `gate_reason`.

---

## 3. Nhận diện ngôn ngữ & 13 thể loại học thuật (Softmax hậu nghiệm)

Hệ thống tự động nhận diện ngôn ngữ (`vi`, `en`, `bilingual`) dựa trên mật độ dấu tiếng Việt, từ chức năng cấp câu (tránh nhầm thuật ngữ kỹ thuật tiếng Anh trong bài tiếng Việt là song ngữ) và độ dài mẫu.

Đối với thể loại, `intake_confidence.py` chấm điểm đồng thời trên **đủ 13 `genre_id` chuẩn**:
1. `thesis_capstone` (Khóa luận / Luận văn tốt nghiệp)
2. `essay_political_social` (Tiểu luận lý luận chính trị & xã hội)
3. `case_study_econ_biz` (Báo cáo Case Study Kinh tế / Quản trị / Luật)
4. `research_imrad` (Báo cáo nghiên cứu khoa học IMRaD)
5. `literature_review` (Tổng quan tài liệu hệ thống / PRISMA)
6. `data_regression_report` (Báo cáo phân tích dữ liệu, thống kê & hồi quy)
7. `software_project` (Báo cáo đồ án phần mềm / Web / CSDL)
8. `lab_report` (Báo cáo thực hành / Phiếu nộp bài Lab)
9. `math_stem_solutions` (Bài giải Toán học / STEM)
10. `network_exam` (Bài thi & Lab Mạng máy tính)
11. `internship_report` (Báo cáo thực tập doanh nghiệp)
12. `presentation_handout` (Tài liệu phát tay thuyết trình)
13. `exam_answer_sheet` (Phiếu trả lời bài thi tự luận / kiểm tra)

### Nạp từ khóa & tính xác suất hậu nghiệm Softmax
- Tự động đọc và gộp thêm trường `keywords` của từng thể loại trong [mandatory_rules.toml](mandatory_rules.toml) nếu tệp tồn tại; nếu chưa có, dùng bộ từ khóa nội bộ đầy đủ làm fallback.
- Từ khóa xuất hiện ở phần tiêu đề hoặc 400 ký tự đầu được cộng thưởng ngữ cảnh; tần suất lặp của cùng một từ bị nén theo $\ln(1 + c)$ để tránh lệch điểm.
- Điểm thô $z_g$ của cả 13 thể loại được chuyển sang phân phối xác suất hậu nghiệm bằng softmax có nhiệt độ $\tau = 2.4$:

$$P(g \mid x) = \frac{\exp((z_g - z_{\max})/\tau)}{\sum_{h=1}^{13} \exp((z_h - z_{\max})/\tau)}$$

- Báo cáo trả về `top_candidates` gồm 3 thể loại có xác suất cao nhất. Nếu khoảng cách xác suất giữa Top-1 và Top-2 nhỏ hơn `0.15` (dấu hiệu đề lai giữa hai thể loại), hệ thống tự động hạ tầng về `NEEDS_CONFIRMATION` và tạo câu hỏi để người dùng chọn hướng chuẩn hóa.

---

## 4. Kiểm toán tổng điểm Rubric (Checksum Audit)

Mô-đun `rubric_audit` trích xuất mốc điểm từng câu, bài hoặc tiêu chí từ bảng `.docx` (ưu tiên cao nhất, độ tin cậy `0.98`), bảng `.pdf` (`pdfplumber`), bảng Markdown và dòng văn bản thuần, đồng thời kiểm tra bất biến tổng điểm:

$$\left|\sum_{i=1}^{n} \text{points}_i - \text{declared\_total}\right| \le 10^{-3}$$

- **Trạng thái `MATCH` (Khớp tổng điểm)**: Cộng bằng chứng xác nhận mạnh ($p = 0.94$) vào log-odds, đưa kết quả rubric lên `AUTO_ACCEPT`. Nếu cung cấp cả đề bài lẫn tệp `--rubric` riêng và hai bên khớp nhau, độ tin cậy tiếp tục tăng nhờ đối chiếu chéo.
- **Trạng thái `MISMATCH` (Lệch tổng điểm)**: Phạt nặng vào log-odds, hạ xuống `NEEDS_CONFIRMATION`, ghi tường minh `computed_total`, `declared_total` và độ lệch `delta = computed_total - declared_total`, đồng thời sinh câu hỏi xác nhận trong `confirmation_questions`.
- **Trạng thái `NO_DECLARED_TOTAL`**: Có các mục điểm nhưng thiếu dòng tổng công bố để kiểm chứng, hạ xuống `NEEDS_CONFIRMATION`.
- **Trạng thái `NOT_FOUND`**: Không thấy phân bổ điểm trong đầu vào (`REJECT_OR_HOLD`).

---

## 5. Phát hiện trang PDF có hình vẽ cần soi PNG bằng mắt

Với mỗi trang PDF, hệ thống gọi `page.get_images(full=True)` và `page.get_drawings()` từ PyMuPDF (`fitz`) để phân tách bảng thông thường với hình vẽ kỹ thuật:
- Trang bị đánh dấu vào `diagram_pages_requiring_vision` khi có **ảnh nhúng thực sự** ($\ge 16 \times 16$ px) **hoặc** có **đồ họa vector phức tạp**: đường cong Bezier (`'c'`), từ 2 đoạn thẳng chéo trở lên (hình học, mũi tên, đồ thị, sơ đồ mạng), hoặc cụm vẽ dày đặc nhiều phần tử.
- Toàn bộ trang bị gắn cờ có độ tin cậy văn bản (`text_confidence`) bị chặn **dưới `0.45`** (tầng `REJECT_OR_HOLD`), và mọi `EvidenceChunk` trích từ trang đó cũng bị hạ độ tin cậy tương ứng để không lọt vào tập bằng chứng `AUTO_ACCEPT`.
- Khi thấy cảnh báo này ở Bước 0, **bắt buộc** xuất PNG các trang liên quan ở độ phân giải từ `150 DPI` trở lên rồi đọc trực tiếp bằng mắt trước khi ghi lời giải mạch điện, sơ đồ mạng, đồ thị hay hình không gian.

---

## 6. Chọn lọc bằng chứng tinh gọn bằng MMR theo ngân sách từ

Khi đề bài, phụ lục và rubric quá dài, nạp toàn bộ vào ngữ cảnh dễ gây loãng thông tin và trùng lặp. Hàm `select_salient_evidence(chunks, query, max_words=500, min_confidence=0.55, lambda_mmr=0.7)` thực hiện 3 bước:

1. **Lọc theo sàn tin cậy**: Loại bỏ mọi đoạn có `confidence < min_confidence` (ví dụ đoạn text nhiễu hoặc nhãn trên trang hình vẽ `< 0.45`).
2. **Đo độ tương đồng**: Dùng `TfidfVectorizer` (hỗ trợ Unicode tiếng Việt, `sublinear_tf=True`, chuẩn hóa $L_2$) để tính $\operatorname{Sim}(c_i, Q)$ và ma trận tương đồng từng đôi $\operatorname{Sim}(c_i, c_j)$. Khi corpus quá ngắn, tự động chuyển sang fallback Bag-of-Words cosine.
3. **Chọn tuần tự theo Maximal Marginal Relevance (MMR)**: Ở mỗi bước, chọn đoạn $c_i$ còn vừa ngân sách từ `max_words` tối đa hóa:

$$\operatorname{MMR}(c_i) = \lambda \cdot \operatorname{Sim}(c_i, Q) - (1 - \lambda) \max_{c_j \in S} \operatorname{Sim}(c_i, c_j)$$

Đồng thời các đoạn trùng lặp hoặc gần trùng lặp ($\max_{c_j \in S} \operatorname{Sim}(c_i, c_j) \ge 0.90$) bị loại ngay để dành trọn ngân sách từ cho thông tin mới.

---

## 7. Hướng dẫn sử dụng CLI & tích hợp Bước 0

Chạy công cụ từ thư mục `skills/academic-docx` trước khi lập dàn ý:

```powershell
python scripts\intake_confidence.py "<de_bai.pdf>" --rubric "<rubric.docx>" --query "yêu cầu trình bày, tiêu chí chấm điểm và công thức chính" --budget-words 600 --json-out "<intake_report.json>"
```

### Các tham số chính
- `<files...>`: Một hoặc nhiều tệp đầu vào (`.pdf`, `.docx`, `.txt`, `.md`). Có thể truyền đồng thời tệp đề bài và tệp mẫu `.docx` để đối chiếu chéo định dạng XML.
- `--rubric <path>`: Tệp rubric chấm điểm riêng (tùy chọn) để đối chiếu chéo với đề bài.
- `--query "..."`: Câu truy vấn trọng tâm cho bước lọc MMR. Nếu để trống, MMR vẫn chọn đoạn đa dạng dựa trên trọng tâm tài liệu và tín hiệu số liệu/trích dẫn.
- `--budget-words <int>`: Giới hạn tổng số từ cho `selected_evidence` (mặc định `600`).
- `--auto-threshold <float>` / `--confirm-threshold <float>`: Tùy chỉnh hai ngưỡng cổng (mặc định `0.85` và `0.55`).
- `--json-out <path>`: Xuất toàn bộ `IntakeReport` dưới dạng JSON chuẩn UTF-8 để lưu vết hoặc truyền sang các bước sau.

### Cách đọc nhanh kết quả ở Bước 0
1. Kiểm tra `diagram_pages_requiring_vision`: nếu khác rỗng, xuất PNG ngay các trang được liệt kê và quan sát trực tiếp.
2. Kiểm tra `rubric_audit`: nếu `status == "MISMATCH"`, ghi rõ độ lệch và hỏi xác nhận ngay.
3. Rà `confirmation_questions`: chỉ hỏi người dùng các mục nằm trong danh sách này (tầng `NEEDS_CONFIRMATION`), tránh hỏi lại những mục đã đạt `AUTO_ACCEPT`.
4. Dùng `detected_genre.value` làm giá trị cho cờ `--genre` khi chạy `scripts/check_docx.py` ở Bước 3.
