# Hướng dẫn trích dẫn học thuật chuẩn APA 7 & IEEE (`citation_guide`)

Tài liệu chuẩn hóa cách trích dẫn trong bài (`in-text citation`) và lập danh mục `TÀI LIỆU THAM KHẢO` cho hai chuẩn phổ biến nhất tại Trường Đại học Tôn Đức Thắng và các trường đại học Việt Nam: **APA 7th edition** và **IEEE**.

---

## 1. Nguyên tắc sống còn: Chỉ dùng nguồn đã xác minh

1. **Tuyệt đối không bịa tài liệu tham khảo**: Không tự nghĩ ra tên tác giả, năm xuất bản, tên tạp chí, số trang, mã ISBN, mã DOI hay đường dẫn URL.
2. **Xác minh bắt buộc trước khi ghi**: Mọi nguồn không nằm trong tài liệu do người dùng cung cấp phải được kiểm tra qua `search_web` để khớp chính xác tên tác giả, nhan đề, năm, nhà xuất bản và **ISBN/DOI** (nếu có).
3. **Không gán quy ước vào sách chưa kiểm chứng**: Chỉ khẳng định một cuốn sách sử dụng quy ước toán học/thuật ngữ nào đó khi đã trực tiếp đọc nội dung của sách đó.
4. **Chọn đúng một chuẩn xuyên suốt toàn bài**:
   - **APA 7**: Phổ biến cho báo cáo môn đại cương, tiểu luận lý luận/xã hội, kinh tế, báo cáo Toán/CNTT yêu cầu kiểu Tác giả - Năm.
   - **IEEE**: Phổ biến cho báo cáo NCKH, đồ án kỹ thuật, bài báo CNTT/Mạng/AI.
   - Nếu đề bài hoặc template Khoa không nêu rõ, ưu tiên kiểm tra thông báo giảng viên; trường hợp báo cáo Toán/tiểu luận Khoa CNTT TDTU dùng mẫu APA 7 là an toàn nhất.

---

## 2. Chuẩn APA 7th Edition (Hệ thống Tác giả - Năm)

### 2.1. Trích dẫn trong văn bản (`In-text Citation`)
- **1 tác giả**: Dạng ngoặc `(Strang, 2016)` hoặc dạng tường thuật `Strang (2016) chỉ ra rằng...`
- **2 tác giả**: Dạng ngoặc `(Anton & Rorres, 2014)`; dạng tường thuật tiếng Việt `Anton và Rorres (2014)`.
- **Từ 3 tác giả trở lên**: Dùng `et al.` (tiếng Anh) hoặc `cộng sự` (tiếng Việt) ngay từ lần đầu: `(Lay et al., 2021)` hoặc `(Đỗ Công Khanh và cộng sự, 2010)`.
- **Cơ quan / tổ chức ban hành**: Lần đầu ghi đầy đủ kèm viết tắt nếu cần `(Bộ Giáo dục và Đào tạo [Bộ GD&ĐT], 2021)`; các lần sau `(Bộ GD&ĐT, 2021)`.
- **Trích nguyên văn hoặc dẫn số liệu trang cụ thể**: Ghi thêm số trang `(Nguyễn Hữu Việt Hưng, 2000, tr. 84)` hoặc `(Strang, 2016, p. 122)`.
- **Lưu ý riêng cho bài giải Toán (Profile A)**: Không rải `(Author, Year)` vào từng bước biến đổi phép tính; giữ tên định lý/thuật toán trong bài và đặt danh mục sách chuẩn APA 7 ở mục `TÀI LIỆU THAM KHẢO`.

### 2.2. Định dạng danh mục Tài liệu tham khảo (APA 7)
- Sắp xếp theo thứ tự bảng chữ cái (báo cáo tiếng Việt tách rõ 2 mục con: **`Tiếng Việt`** và **`Tiếng Anh`**).
- Canh lề thụt treo (**Hanging indent** `1.27 cm` / `0.5 inch`), dùng hàm `add_reference_list` trong [../scripts/docx_helpers.py](../scripts/docx_helpers.py).

| Loại nguồn | Mẫu cấu trúc APA 7 | Ví dụ đã xác minh |
| --- | --- | --- |
| **Sách (Book)** | Họ, T. T. (Năm). *Nhan đề sách: Phụ đề* (ấn bản nếu có). Nhà xuất bản. | Anton, H., & Rorres, C. (2014). *Elementary Linear Algebra: Applications Version* (11th ed.). John Wiley & Sons. |
| **Chương sách có chủ biên** | Họ tác giả chương, T. T. (Năm). Tên chương. Trong T. Chủ biên (Chủ biên), *Nhan đề sách* (tr. xx-yy). Nhà xuất bản. | *(Tra đúng tên chủ biên, tên chương và số trang thật của ấn bản trước khi ghi.)* |
| **Bài báo khoa học (Journal)** | Họ, T. T., & Họ, T. B. (Năm). Tên bài báo viết hoa chữ đầu. *Tên Tạp Chí*, *Tập*(Số), trang đầu-trang cuối. https://doi.org/... | Gruenwald, J. (2009). Novel botanical ingredients for beverages. *Clinics in Dermatology*, *27*(2), 210-216. https://doi.org/10.1016/j.clindermatol.2008.11.003 |
| **Website / Tài liệu trực tuyến** | Tác giả / Tổ chức. (Năm, Ngày Tháng). *Tiêu đề trang*. Tên website (bỏ nếu trùng tác giả). URL | Python Software Foundation. (2024). *ipaddress: IPv4/IPv6 manipulation library*. Python Documentation. https://docs.python.org/3/library/ipaddress.html |
| **Văn bản pháp luật VN** | Cơ quan ban hành. (Năm). *Tên văn bản và số ký hiệu*. Nguồn cơ sở dữ liệu (nếu truy cập trực tuyến). | Quốc hội. (2019). *Bộ luật Lao động số 45/2019/QH14*. Cơ sở dữ liệu quốc gia về văn bản pháp luật. |
| **Giáo trình VN & Văn kiện Đảng** | Cơ quan biên soạn / Tác giả. (Năm). *Tên giáo trình / văn kiện* (Tập nếu có). Nhà xuất bản. | Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Triết học Mác - Lênin (Dành cho bậc đại học hệ không chuyên lý luận chính trị)*. NXB Chính trị quốc gia Sự thật. |

*(Lưu ý với Nghị định / Thông tư VN: ghi rõ cơ quan ban hành như `Chính phủ. (2020). *Nghị định số 15/2020/NĐ-CP quy định xử phạt vi phạm hành chính trong lĩnh vực bưu chính, viễn thông, tần số vô tuyến điện*.` hoặc `Bộ Tài chính. (2021). *Thông tư số 80/2021/TT-BTC hướng dẫn thi hành một số điều của Luật Quản lý thuế*.`)*

---

## 3. Chuẩn IEEE (Hệ thống đánh số trong ngoặc vuông)

### 3.1. Trích dẫn trong văn bản (`In-text Citation`)
- Đánh số tăng dần theo **thứ tự xuất hiện lần đầu trong bài**: `[1]`, `[2]`, `[3]`.
- Đặt trích dẫn ngay trước dấu chấm cuối câu: `...được chứng minh trong nghiên cứu trước [1].`
- Trích nhiều nguồn cùng lúc: `[1], [3]` hoặc nối dải liên tiếp `[1]-[3]`.
- Trích cụ thể trang hoặc điều luật: `[2, tr. 45]`, `[4, Điều 5]`.

### 3.2. Định dạng danh mục Tài liệu tham khảo (IEEE)
- **Xếp theo thứ tự số `[1]`, `[2]`, `[3]`** khớp trình tự xuất hiện trong bài (KHÔNG xếp theo bảng chữ cái).

| Loại nguồn | Mẫu cấu trúc IEEE | Ví dụ chuẩn |
| --- | --- | --- |
| **Sách** | `[#]` T. T. Họ, *Tên Sách*, ấn bản. Thành phố, Quốc gia: Nhà xuất bản, Năm. | `[1]` G. Strang, *Introduction to Linear Algebra*, 5th ed. Wellesley, MA, USA: Wellesley-Cambridge Press, 2016. |
| **Chương sách** | `[#]` T. T. Họ, "Tên chương," trong *Tên Sách*, T. Chủ biên, Ed. Thành phố: NXB, Năm, tr. xx-yy. | *(Điền đúng thông tin ấn bản đã kiểm chứng.)* |
| **Bài báo khoa học** | `[#]` T. T. Họ, "Tên bài báo," *Tên Tạp chí viết tắt*, vol. X, no. Y, pp. xx-yy, Tháng Năm, doi: ... | `[2]` S. K. Kenue and J. F. Greenleaf, "Limited angle multifrequency diffraction tomography," *IEEE Trans. Sonics Ultrason.*, vol. SU-29, no. 6, pp. 213-217, Jul. 1982. |
| **Website / Docs** | `[#]` T. T. Họ / Tổ chức. "Tiêu đề trang." Tên website. URL (truy cập ngày Tháng Năm). | `[3]` Python Software Foundation. "ipaddress: IPv4/IPv6 manipulation library." Python Documentation. https://docs.python.org/3/library/ipaddress.html (truy cập 16/12/2026). |
| **Văn bản pháp luật VN** | `[#]` *Tên loại văn bản: Số ký hiệu*, Cơ quan ban hành, Năm. | `[4]` *Bộ luật Lao động: Số 45/2019/QH14*, Quốc hội nước CHXHCN Việt Nam, 2019. |
| **Giáo trình VN** | `[#]` Cơ quan / Tác giả, *Tên giáo trình*. Thành phố: Nhà xuất bản, Năm. | `[5]` Bộ Giáo dục và Đào tạo, *Giáo trình Kinh tế chính trị Mác - Lênin*. Hà Nội: NXB Chính trị quốc gia Sự thật, 2021. |

---

## 4. Kho nguồn cơ bản đã xác minh sẵn (dùng lại an toàn)

### 4.1. Toán & Đại số tuyến tính
- Đỗ Công Khanh (Chủ biên), Ngô Thu Lương, & Nguyễn Minh Hằng. (2010). *Đại số tuyến tính*. NXB Đại học Quốc gia TP. Hồ Chí Minh.
- Nguyễn Hữu Việt Hưng. (2000). *Đại số tuyến tính*. NXB Đại học Quốc gia Hà Nội.
- Anton, H., & Rorres, C. (2014). *Elementary Linear Algebra: Applications Version* (11th ed.). John Wiley & Sons.
- Larson, R. (2017). *Elementary Linear Algebra* (8th ed.). Cengage Learning.
- Lay, D. C., Lay, S. R., & McDonald, J. J. (2021). *Linear Algebra and Its Applications* (6th ed.). Pearson.
- Strang, G. (2016). *Introduction to Linear Algebra* (5th ed.). Wellesley-Cambridge Press.

### 4.2. Giáo trình Lý luận chính trị Bộ GD&ĐT (2021, hệ không chuyên) & Văn kiện Đảng
- Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Triết học Mác - Lênin* (ISBN `978-604-57-6594-4`). NXB Chính trị quốc gia Sự thật.
- Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Kinh tế chính trị Mác - Lênin* (ISBN `978-604-57-6588-3`). NXB Chính trị quốc gia Sự thật.
- Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Chủ nghĩa xã hội khoa học* (ISBN `978-604-57-6586-9`). NXB Chính trị quốc gia Sự thật.
- Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Tư tưởng Hồ Chí Minh* (ISBN `978-604-57-6592-0`). NXB Chính trị quốc gia Sự thật.
- Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Lịch sử Đảng Cộng sản Việt Nam* (ISBN `978-604-57-6590-6`). NXB Chính trị quốc gia Sự thật.
- Đảng Cộng sản Việt Nam. (2021). *Văn kiện Đại hội đại biểu toàn quốc lần thứ XIII* (Tập I, ISBN `978-604-57-6616-3`; Tập II, ISBN `978-604-57-6617-0`). NXB Chính trị quốc gia Sự thật.
