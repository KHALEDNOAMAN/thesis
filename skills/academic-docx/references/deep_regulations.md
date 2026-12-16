# Cẩm nang Quy định Học thuật Bắt buộc Cấp sâu (`deep_regulations`)

Tài liệu này quy định các tiêu chuẩn kỹ thuật và học thuật bắt buộc ở mức chi tiết cho toàn bộ 13 loại tài liệu trong `academic-docx-studio`, đóng vai trò nguồn quy chiếu song hành với tệp cấu hình máy [mandatory_rules.toml](mandatory_rules.toml) và bộ kiểm định tự động [../scripts/check_docx.py](../scripts/check_docx.py).

---

## 1. Chuẩn ký hiệu Toán học và Đại lượng quốc tế (ISO 80000-2:2019)

Mọi tài liệu chứa công thức toán, thống kê, vật lý, kỹ thuật đều tuân thủ **ISO 80000-2:2019** (*Quantities and units - Part 2: Mathematics*):

1. **Biến số in nghiêng, toán tử và hàm chuẩn đứng thẳng (Roman upright)**:
   - Biến số vô hướng ($x, y, t, n, \alpha, \beta$) in nghiêng trong OMML (`Cambria Math`).
   - Toàn bộ hàm và toán tử chuẩn phải **đứng thẳng** (`<m:nor/>` trong OMML hoặc `\operatorname{...}` trong LaTeX):
     `sin`, `cos`, `tan`, `cot`, `ln`, `log`, `exp`, `lim`, `sup`, `inf`, `max`, `min`, `det`, `rank`, `tr`, `diag`, `ker`, `dim`.
   - Hằng số toán học thuần ($\mathrm{e}$, $\mathrm{i}$, $\pi$) và ký hiệu vi phân ($\mathrm{d}x$) theo chuẩn ISO 80000-2 đặt đứng thẳng khi trình bày báo cáo khoa học chuẩn mực; vector và ma trận dùng in đậm đứng ($\mathbf{A}, \mathbf{x}$) hoặc in hoa nghiêng nhất quán xuyên suốt toàn bài.
2. **Dấu trừ toán học chuẩn `U+2212` (`−`)**:
   - Bên trong công thức toán (OMML) và bảng số âm, dùng dấu trừ toán học `−` (`U+2212`), không dùng dấu gạch nối ngắn `-` (`U+002D`) ghép rời cho phép trừ hai ngôi hay số âm trong công thức.
   - Không để lọt toán tử lập trình thô (`!=`, `>=`, `<=`, `->`) trong đoạn văn xuôi thông thường; chỉ được phép dùng bên trong khung mã nguồn `Consolas` (`add_code_block`) hoặc biểu diễn bằng chữ tự nhiên (`khác`, `lớn hơn hoặc bằng`, `nhỏ hơn hoặc bằng`, `suy ra`) hoặc công thức OMML (`≠`, `≥`, `≤`, `→`).
3. **Khoảng trắng giữa giá trị số và đơn vị đo**:
   - Giữa số và đơn vị SI phải có đúng một khoảng trắng không ngắt dòng (`15 ms`, `25.4 cm`, `95 %` hoặc `95%` theo quy ước APA 7 khi viết phần trăm trong văn bản thống kê, riêng đơn vị vật lý như `12 V`, `50 Hz`, `2.4 GHz`, `100 kg` bắt buộc có khoảng trắng; riêng ký hiệu góc `45°` viết sát số).
4. **Đánh số phương trình và dẫn chiếu**:
   - Phương trình quan trọng cần dẫn lại trong bài được đặt ở chế độ hiển thị (`display equation`) với số hiệu căn phải trong ngoặc đơn `(1.1)`, `(2.3)` hoặc `(1)`, `(2)`. Khi nhắc trong văn xuôi viết rõ `Phương trình (2.1)` hoặc `công thức (3.2)`.

---

## 2. Chuẩn báo cáo định lượng APA 7 JARS-Quant

Áp dụng bắt buộc cho `data_regression_report`, `research_imrad` định lượng, và chương thực nghiệm của `thesis_capstone` (tham chiếu APA 7th ed. và khung JARS-Quant):

1. **Ký hiệu thống kê in nghiêng theo APA 7**:
   - Các ký hiệu chữ cái Latinh biểu thị đại lượng thống kê viết nghiêng: *$n$*, *$N$*, *$M$*, *$SD$*, *$SE$*, *$t$*, *$F$*, *$p$*, *$r$*, *$R^2$*, *$\text{Adj. } R^2$*, *$df$*. Các chữ cái Hy Lạp ($\alpha, \beta, \sigma, \chi^2$) giữ đứng thẳng.
2. **Đầy đủ bộ chỉ số báo cáo cho kiểm định và hồi quy**:
   - **Kiểm định $t$**: báo cáo bậc tự do, giá trị thống kê, trị số $p$ và khoảng tin cậy 95%:
     - Ví dụ: `t(48) = 3.42, p = .001, 95% CI [0.41, 1.59]`.
   - **Kiểm định $F$ (ANOVA / ý nghĩa toàn mô hình hồi quy)**: ghi đủ hai bậc tự do $(df_1, df_2)$:
     - Ví dụ: `F(3, 96) = 28.14, p < .001`.
   - **Mô hình hồi quy tuyến tính / đa biến**: bắt buộc trình bày tối thiểu `R²` (`R^2`), `Adj. R²`, sai số chuẩn ước lượng hoặc `RMSE` / `MAE`, bảng hệ số ước lượng gồm $\hat{\beta}_j$, $SE(\hat{\beta}_j)$, $t$, $p$, và khoảng tin cậy `95% CI`.
   - **Quy tắc trị số $p$**: ghi chính xác đến 3 chữ số thập phân (`p = .014`, không ghi `p = 0.000` mà ghi `p < .001`); khi báo cáo song ngữ tiếng Việt có thể dùng `p = 0,014` hoặc `p = 0.014` nhưng phải **thống nhất một dấu thập phân** toàn bài.
3. **Chẩn đoán giả định hồi quy (Regression Diagnostics)**:
   - Mọi báo cáo hồi quy (`special_checks = ["apa_jars_stats", "regression_diagnostics"]`) phải kiểm chứng tường minh 4 trụ cột giả định cổ điển:
     1. **Tuyến tính & biểu đồ phần dư**: đồ thị `Residuals vs. Fitted` không xuất hiện quy luật cong hệ thống.
     2. **Phân phối chuẩn phần dư**: kiểm định **Shapiro-Wilk** (hoặc Jarque-Bera / Q-Q Plot) kèm giá trị thống kê và $p$-value.
     3. **Phương sai đồng nhất (Homoscedasticity)**: kiểm định **Breusch-Pagan** (hoặc White); nếu vi phạm ($p < 0.05$), báo cáo sai số chuẩn vững (Huber-White HC3) thay vì giữ nguyên SE cổ điển.
     4. **Độc lập phần dư & đa cộng tuyến**: chỉ số **Durbin-Watson** (dữ liệu chuỗi thời gian / thứ tự) và hệ số phóng đại phương sai **VIF** (`VIF < 5` là an toàn, `VIF >= 10` cảnh báo đa cộng tuyến nghiêm trọng), kết hợp phát hiện điểm ảnh hưởng mạnh bằng **Cook's Distance** ($D_i > 4/n$).

---

## 3. Quy chuẩn đánh số Hình, Bảng, Công thức theo IEEE và APA 7

1. **Vị trí chú thích (Caption) là bất biến toàn cục**:
   - **Bảng (`Bảng` / `Table`)**: chú thích đặt **NGAY PHÍA TRÊN** bảng, bật `keep_with_next = True` để tiêu đề bảng không bị tách sang trang khác.
   - **Hình (`Hình` / `Figure`)**: chú thích đặt **NGAY PHÍA DƯỚI** ảnh hoặc khung ảnh; đoạn chứa ảnh/khung ảnh bật `keep_with_next = True` để hình luôn đi liền chú thích.
   - Mọi chú thích phải dùng **trường động Word** (`SEQ` hoặc `STYLEREF + SEQ`), tuyệt đối không gõ số tĩnh bằng tay.
2. **Khác biệt định dạng IEEE và APA 7**:
   - **IEEE**: Bảng thường đánh số La Mã (`TABLE I`) hoặc theo chương (`Bảng 3.1` trong báo cáo tiếng Việt theo mẫu đơn vị), tiêu đề bảng đặt phía trên; Hình dùng viết tắt `Fig. 1.` (tiếng Anh) hoặc `Hình 3.1:` (tiếng Việt) đặt phía dưới; công thức đánh số `(1)`, `(2)` căn phải; dẫn chiếu trong văn bản ghi `Fig. 1` (trừ đầu câu ghi `Figure 1`), `Table I`, `(1)`.
   - **APA 7**: Bảng đánh số Ả Rập (`Table 1` / `Bảng 1`), tiêu đề bảng đặt phía trên (có thể tách dòng in đậm số bảng + dòng tên bảng in nghiêng trong bản tiếng Anh chuẩn APA 7, hoặc một dòng trường động `Bảng X.Y: ...` theo mẫu đơn vị đào tạo); ghi chú bảng (`Ghi chú:` / `Note.`) đặt ngay dưới đáy bảng.
3. **Nguyên tắc dẫn chiếu trước khi chèn**:
   - Mọi hình và bảng đều phải được nhắc tên ít nhất một lần trong đoạn văn phía trước (`như thể hiện tại Bảng 2.1`, `Hình 3.2 minh họa...`). Không thả bảng hoặc hình đứng trơ giữa hai mục mà không có câu phân tích.

---

## 4. Song ánh Trích dẫn trong bài và Danh mục Tài liệu tham khảo (Citation Bijection)

Áp dụng cho mọi tài liệu có mục `TÀI LIỆU THAM KHẢO` / `REFERENCES` (kiểm tự động bởi Nhóm 9 trong `check_docx.py`):

1. **Tính ánh xạ 1-1 (Bijection)**:
   - Mọi nguồn được trích trong thân bài phải xuất hiện trong danh mục `TÀI LIỆU THAM KHẢO`.
   - Ngược lại, mọi mục liệt kê trong `TÀI LIỆU THAM KHẢO` phải được trích dẫn ít nhất một lần trong thân bài (ngoại lệ duy nhất: bài giải Toán `math_stem_solutions` theo quy ước không rải `(Author, Year)` vào từng bước biến đổi mà liệt kê giáo trình tham khảo chính ở cuối bài).
2. **Với chuẩn IEEE (`[1]`, `[2]`, `[1]-[3]`)**:
   - Đánh số tăng dần đúng thứ tự xuất hiện lần đầu trong bài; không nhảy cóc số (ví dụ có `[1]` và `[3]` nhưng thiếu `[2]`).
   - Mọi `[k]` xuất hiện trong thân bài phải khớp đúng mục `[k]` ở danh mục cuối bài.
3. **Với chuẩn APA 7 (`(Họ, Năm)` hoặc `Họ (Năm)`)**:
   - Trùng khớp chính xác họ tác giả (hoặc tên cơ quan) và năm xuất bản giữa trích dẫn trong bài và danh mục cuối bài.
   - Danh mục xếp theo thứ tự bảng chữ cái A-Z (bài tiếng Việt tách nhóm *Tiếng Việt* trước, *Tiếng Anh* sau hoặc gộp chung theo quy định đơn vị), canh thụt treo `1.27 cm`.
4. **Kiểm chứng mã định danh thực**:
   - Mọi ISBN-10 (mod 11) và ISBN-13 (mod 10) phải đúng chữ số kiểm tra toán học và khớp đúng ấn bản thật; không bịa ISBN hoặc DOI. Nếu nguồn chính thức không có ISBN (ví dụ văn bản pháp luật, tiêu chuẩn ISO, một số giáo trình cũ), để trống mã ISBN và dẫn số hiệu văn bản hoặc DOI thật.

---

## 5. Trích dẫn Văn bản Pháp luật và Tài liệu Chính thống Việt Nam

Áp dụng cho `essay_political_social`, `case_study_econ_biz` và các chương bối cảnh pháp lý trong `thesis_capstone`:

1. **Định dạng số hiệu bắt buộc**:
   - Ghi đủ **tên loại văn bản**, **số ký hiệu**, **ngày ban hành** (khi cần xác định hiệu lực) và **cơ quan ban hành**:
     - Luật / Bộ luật: `Quốc hội nước Cộng hòa xã hội chủ nghĩa Việt Nam. (2020). *Luật Doanh nghiệp số 59/2020/QH14*. Cơ sở dữ liệu quốc gia về văn bản pháp luật.`
     - Nghị định: `Chính phủ. (2020). *Nghị định số 15/2020/NĐ-CP quy định xử phạt vi phạm hành chính trong lĩnh vực bưu chính, viễn thông, tần số vô tuyến điện, công nghệ thông tin và giao dịch điện tử*.`
     - Thông tư: `Bộ Tài chính. (2021). *Thông tư số 80/2021/TT-BTC hướng dẫn thi hành một số điều của Luật Quản lý thuế*.`
2. **Trích dẫn điều khoản trong văn bản**:
   - Dẫn cụ thể từ nhỏ đến lớn hoặc lớn đến nhỏ nhất quán: `theo điểm a khoản 2 Điều 17 Luật Doanh nghiệp số 59/2020/QH14 (Quốc hội, 2020)` hoặc viết tắt sau khi đã định nghĩa.
   - Luôn kiểm tra **tình trạng hiệu lực** (còn hiệu lực, đã sửa đổi bổ sung hay hết hiệu lực) trước khi phân tích tình huống pháp lý.
3. **Giáo trình Lý luận chính trị và Văn kiện Đảng**:
   - Ghi rõ tên cơ quan biên soạn (`Bộ Giáo dục và Đào tạo`, `Đảng Cộng sản Việt Nam`), năm xuất bản đúng ấn bản (ví dụ bộ 5 giáo trình năm 2021 hệ không chuyên của NXB Chính trị quốc gia Sự thật), không trích dẫn trang blog hay nguồn tổng hợp không chính thức.

---

## 6. Ma trận truy vết yêu cầu SRS cho Đồ án Phần mềm (ISO/IEC/IEEE 29148)

Áp dụng cho `software_project` và khóa luận phát triển hệ thống (`special_checks` chứa `"srs_traceability"`):

1. **Chuỗi truy vết khép kín `REQ <-> UC <-> ERD <-> TestCase`**:
   - Mỗi yêu cầu chức năng (`FR-01`, `FR-02`, ...) và phi chức năng (`NFR-01`, ...) ở Chương 3 phải có mã định danh duy nhất.
   - Mỗi mã `FR-xx` phải ánh xạ được tới ít nhất một Use Case (`UC-xx`), thực thể/bảng dữ liệu tương ứng trong ERD (tên bảng và cột thống nhất giữa sơ đồ và từ điển dữ liệu), và ít nhất một kịch bản kiểm thử (`TC-xx`) ở Chương 4.
2. **Bảng Ma trận truy vết (Requirements Traceability Matrix - RTM)**:
   - Nên có bảng 5 cột gọn ở cuối Chương 3 hoặc mục Kiểm thử Chương 4: `Mã yêu cầu (REQ)` | `Use Case (UC)` | `Bảng CSDL (ERD)` | `Mã kiểm thử (TC)` | `Trạng thái`.
3. **Kiểm thử bao phủ trường hợp biên và ngoại lệ**:
   - Không chỉ liệt kê kịch bản thành công (*happy path*); mỗi nhóm chức năng trọng tâm phải có kiểm thử đầu vào sai định dạng, vượt biên, xác thực/phân quyền trái phép.

---

## 7. Chuẩn PRISMA 2020 cho Tổng quan Tài liệu Hệ thống

Áp dụng cho `literature_review` (`special_checks` chứa `"prisma_flow"`):

1. **Chuỗi tìm kiếm tái lập được (Reproducible Search String)**:
   - Ghi nguyên văn truy vấn Boolean (`AND`, `OR`, `NOT`, dấu ngoặc kép, wildcard) áp dụng trên từng cơ sở dữ liệu (Scopus, Web of Science, IEEE Xplore, ACM Digital Library, PubMed, Google Scholar), kèm **ngày truy vấn cuối cùng** và **khung thời gian lọc**.
2. **Tiêu chí Chọn lọc (Inclusion) và Loại trừ (Exclusion)**:
   - Trình bày thành bảng đối chiếu rõ ràng theo ngôn ngữ, năm xuất bản, loại hình ấn phẩm (bài báo phản biện đồng cấp), phạm vi đối tượng và khả năng truy cập toàn văn.
3. **Sơ đồ luồng PRISMA 2020 (Flow Diagram) khớp số học 100%**:
   - Bốn giai đoạn bắt buộc có số đếm kiểm chứng cộng trừ chính xác:
     1. **Nhận diện (Identification)**: tổng bản ghi thu được từ từng CSDL ($n_{\text{total}}$) trừ số bản ghi trùng lặp ($n_{\text{dup}}$) bằng số bản ghi đưa vào sàng lọc ($n_{\text{screen}}$).
     2. **Sàng lọc tiêu đề và tóm tắt (Screening)**: $n_{\text{screen}} - n_{\text{excl, title/abs}} = n_{\text{fulltext}}$.
     3. **Đánh giá toàn văn (Eligibility)**: $n_{\text{fulltext}} - n_{\text{excl, reasons}} = n_{\text{included}}$ (bắt buộc thống kê số lượng theo **từng lý do loại trừ**).
     4. **Đưa vào tổng hợp (Included)**: tổng số nghiên cứu chính thức phân tích định tính/định lượng ($n_{\text{included}}$).
4. **Đánh giá chất lượng và phân tích nguy cơ thiên lệch (Quality Assessment / Risk of Bias)**:
   - Nêu rõ bộ tiêu chí chấm điểm chất lượng nghiên cứu sơ cấp và bàn luận các mối đe dọa đến độ giá trị (publication bias, language bias, selection bias).

---

## 8. Bảo mật thông tin doanh nghiệp và Tuân thủ NDA

Áp dụng bắt buộc cho `internship_report` và `software_project` (`special_checks` chứa `"nda_secret_scan"`):

1. **Tuyệt đối không để lọt thông tin định danh bí mật trong văn bản, đoạn mã hoặc ảnh chụp**:
   - Cấm tuyệt đối các chuỗi khóa xác thực và cấu hình nhạy cảm: `API_KEY`, `SECRET_KEY`, `BEGIN RSA PRIVATE KEY`, `password=`, `Bearer `, token OAuth/JWT thật, chuỗi kết nối CSDL thật có tài khoản/mật khẩu.
   - Không đưa địa chỉ IP nội bộ thật (`10.0.x.x`, `192.168.x.x`, tên miền nội bộ doanh nghiệp) vào báo cáo thực tập hoặc đồ án phần mềm; thay bằng giá trị ẩn danh hóa như `https://api.example.com`, `<REDACTED_TOKEN>`, `os.environ["API_KEY"]`.
   - *(Lưu ý: quy tắc lọc địa chỉ `10.0.` / `192.168.` chỉ kích hoạt trên thể loại gắn cờ `nda_secret_scan`, không áp dụng cho bài thi chia mạng con `network_exam`.)*
2. **Ẩn danh hóa dữ liệu kinh doanh và ảnh chụp màn hình**:
   - Làm mờ hoặc thay bằng dữ liệu mẫu giả lập đối với tên khách hàng thật, số điện thoại, email, số tài khoản ngân hàng, doanh thu nội bộ chưa công bố công khai.
   - Không dán mã nguồn độc quyền dài của doanh nghiệp; chỉ minh họa bằng sơ đồ kiến trúc mức khái niệm hoặc mã giả (pseudocode) đã được người hướng dẫn tại doanh nghiệp phê duyệt.

---

## 9. Vệ sinh bố cục, Anti-Orphan và Chống lỗi hình thức

1. **Chống Heading mồ côi**:
   - Mọi `Heading 1/2/3/4` đều bật `keep_with_next = True`.
   - Không để Heading nằm cuối tài liệu mà không có nội dung theo sau; không đặt hai Heading cùng cấp đứng liền kề nhau mà không có đoạn dẫn, bảng hoặc hình ở giữa.
2. **Bảng dữ liệu chuẩn học thuật**:
   - Mọi bảng dữ liệu có viền từ 2 hàng x 2 cột trở lên phải có `<w:tblHeader/>` ở hàng đầu để tự động lặp tiêu đề khi sang trang, và `<w:cantSplit/>` trên mọi hàng để không bị xé đôi một dòng dữ liệu qua hai trang.
3. **Vệ sinh dấu câu và phông chữ**:
   - Không dùng dấu em-dash (`—`) và en-dash (`–`) trong văn xuôi học thuật (xem chi tiết [style_de_ai.md](style_de_ai.md)); không dùng hai đoạn trống liên tiếp để đẩy trang; đảm bảo 100% run chữ có đủ 4 thuộc tính `w:rFonts` (`ascii`, `hAnsi`, `cs`, `eastAsia`) nhằm loại bỏ fallback font CJK khi xuất PDF.
