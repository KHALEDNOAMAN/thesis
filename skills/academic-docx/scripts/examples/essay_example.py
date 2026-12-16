"""
VÍ DỤ THAM KHẢO — Dựng một tiểu luận học thuật hoàn chỉnh bằng docx_helpers.py.

Chủ đề minh họa: Vận dụng quy luật lượng chất trong phép biện chứng duy vật
vào phương pháp tự học của sinh viên ngành Công nghệ thông tin.
- Có trang bìa đơn giản, Mục lục trường động, Phần Mở đầu, 2 Chương,
  Bảng tổng hợp (tblHeader + Caption động), đoạn mã minh họa ngắn (Consolas),
  Phần Kết luận và Tài liệu tham khảo chuẩn APA 7 (100% nguồn thật đã xác minh).
- Mặc định lưu ra `./output/tieu_luan_mau.docx`; hỗ trợ cờ --out để ghi tới vị trí khác.
"""
import argparse
import os
import pathlib
import sys
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from docx_helpers import (
    add_bullets,
    add_code_block,
    add_heading_numbered,
    add_plain_paragraph,
    add_reference_list,
    add_table_from_rows,
    add_toc_field,
    configure_normal_style,
    sanitize_docx_package,
    set_page_margins,
    set_rfonts_all,
)

DEFAULT_OUT = os.path.join(".", "output", "tieu_luan_mau.docx")


def _add_cover_line(doc, text, size_pt=14, bold=False, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.25
    pf.first_line_indent = Pt(0)
    r = p.add_run(text)
    set_rfonts_all(r, "Times New Roman")
    r.font.size = Pt(size_pt)
    r.bold = bold
    return p


def build_sample_essay(out_path: str) -> str:
    """Dựng tệp tiểu luận mẫu sạch dấu vết AI, sạch metadata và chuẩn hình thức TDTU."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc = docx.Document()
    configure_normal_style(doc, font_name="Times New Roman", size_pt=13, line_spacing=1.3)
    set_page_margins(doc, top_cm=3.0, bottom_cm=3.0, left_cm=3.5, right_cm=2.0)

    # 1. Trang bìa đơn giản chuẩn học thuật
    _add_cover_line(doc, "TRƯỜNG ĐẠI HỌC TÔN ĐỨC THẮNG", size_pt=14, bold=True, space_after=4)
    _add_cover_line(doc, "KHOA CÔNG NGHỆ THÔNG TIN", size_pt=14, bold=True, space_after=48)
    _add_cover_line(doc, "TIỂU LUẬN KẾT THÚC HỌC PHẦN", size_pt=16, bold=True, space_after=10)
    _add_cover_line(doc, "MÔN: TRIẾT HỌC MÁC - LÊNIN", size_pt=14, bold=True, space_after=24)
    _add_cover_line(
        doc,
        "VẬN DỤNG QUY LUẬT CHUYỂN HÓA TỪ NHỮNG THAY ĐỔI VỀ LƯỢNG DẪN ĐẾN NHỮNG THAY ĐỔI VỀ CHẤT VÀO PHƯƠNG PHÁP TỰ HỌC CỦA SINH VIÊN NGÀNH CÔNG NGHỆ THÔNG TIN",
        size_pt=15,
        bold=True,
        space_after=48,
    )
    _add_cover_line(doc, "Giảng viên hướng dẫn: ThS. Nguyễn Văn C", size_pt=13, bold=False, space_after=8)
    _add_cover_line(doc, "Sinh viên thực hiện: Nguyễn Văn A", size_pt=13, bold=False, space_after=6)
    _add_cover_line(doc, "MSSV: SV000001", size_pt=13, bold=False, space_after=96)
    _add_cover_line(doc, "THÀNH PHỐ HỒ CHÍ MINH, NĂM 2026", size_pt=13, bold=True, space_after=0)

    # 2. Trang Mục lục động (dùng đoạn tiêu đề thường để MỤC LỤC không tự liệt kê chính nó trong TOC)
    toc_p = add_plain_paragraph(
        doc,
        "MỤC LỤC",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=16,
        bold=True,
        first_line_cm=0,
        space_after=10,
        keep_with_next=True,
    )
    toc_p.paragraph_format.page_break_before = True
    add_toc_field(doc, levels="1-3")

    # 3. Phần Mở đầu
    add_heading_numbered(doc, "PHẦN MỞ ĐẦU", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Trong chương trình đào tạo bậc đại học ngành Công nghệ thông tin, khối lượng kiến thức nền tảng và kỹ năng lập trình thay đổi liên tục theo từng học kỳ. Nhiều sinh viên năm nhất và năm hai thường gặp tình trạng học dồn trước kỳ thi hoặc chuyển đổi công cụ quá nhanh khi chưa nắm vững cú pháp cơ bản, dẫn đến kết quả thực hành thiếu ổn định. Xuất phát từ thực tế đó, bài tiểu luận chọn tìm hiểu quy luật chuyển hóa từ những thay đổi về lượng dẫn đến những thay đổi về chất trong phép biện chứng duy vật và vận dụng vào việc tổ chức quá trình tự học của sinh viên.",
    )
    add_plain_paragraph(
        doc,
        "Mục tiêu của bài viết gồm hai nội dung chính: hệ thống hóa các phạm trù cốt lõi của quy luật lượng chất dựa trên giáo trình chuẩn của Bộ Giáo dục và Đào tạo, và đề xuất lộ trình rèn luyện tự học theo giai đoạn cho sinh viên Công nghệ thông tin. Về phạm vi, bài viết tập trung vào hoạt động tự học ngoài giờ lên lớp của sinh viên đại học thông qua phương pháp phân tích tài liệu và tổng hợp kinh nghiệm thực hành. Bố cục bài gồm hai chương nội dung chính kèm phần kết luận và danh mục tài liệu tham khảo.",
    )

    # 4. Chương 1
    add_heading_numbered(doc, "CHƯƠNG 1. CƠ SỞ LÝ LUẬN VỀ QUY LUẬT LƯỢNG CHẤT", level=1, page_break_before=True)
    add_heading_numbered(doc, "1.1. Khái niệm chất và lượng trong phép biện chứng duy vật", level=2)
    add_plain_paragraph(
        doc,
        "Theo Giáo trình Triết học Mác - Lênin (Bộ Giáo dục và Đào tạo, 2021), chất là phạm trù triết học dùng để chỉ tính quy định khách quan vốn có của sự vật, hiện tượng; đó là sự thống nhất hữu cơ của các thuộc tính, yếu tố tạo nên sự vật, làm cho nó là nó mà không phải là cái khác. Chất gắn liền với phương thức liên kết giữa các yếu tố cấu thành sự vật và biểu hiện qua nhiều thuộc tính cơ bản trong từng mối quan hệ xác định.",
    )
    add_plain_paragraph(
        doc,
        "Lượng là phạm trù triết học dùng để chỉ tính quy định vốn có của sự vật về mặt quy mô, trình độ phát triển, số lượng các yếu tố cấu thành, tốc độ hay nhịp điệu vận động. Trong thực tế, sự phân biệt giữa chất và lượng chỉ mang tính tương đối vì cùng một chỉ số có thể đóng vai trò là lượng trong quan hệ này nhưng lại phản ánh chất trong quan hệ khác.",
    )

    add_table_from_rows(
        doc,
        headers=["Phạm trù", "Nội hàm cốt lõi", "Ví dụ gắn với việc học lập trình"],
        rows=[
            ["Chất", "Tính quy định tạo nên bản chất và trình độ hiện có của sự vật.", "Năng lực tự phân tích bài toán và xây dựng chương trình chạy ổn định."],
            ["Lượng", "Quy mô, số lượng, tốc độ tích lũy các yếu tố cấu thành.", "Số giờ thực hành mã nguồn, số bài tập thuật toán và số dự án đã làm."],
            ["Độ", "Khoảng giới hạn mà sự thay đổi về lượng chưa làm thay đổi căn bản về chất.", "Giai đoạn luyện tập cú pháp ban đầu khi chưa đủ kinh nghiệm xử lý lỗi phức tạp."],
            ["Điểm nút", "Giới hạn tại đó sự tích lũy về lượng đủ để dẫn tới bước nhảy về chất.", "Mốc hoàn thành đồ án đầu tiên làm chủ trọn vẹn quy trình từ thiết kế tới kiểm thử."],
        ],
        col_widths_cm=[2.6, 6.2, 6.7],
        align_cols=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        caption_text="Tóm tắt bốn phạm trù cơ bản của quy luật lượng chất và ví dụ minh họa.",
        caption_label="Bảng",
        chapter_numbered=False,
    )

    add_heading_numbered(doc, "1.2. Mối quan hệ biện chứng và ý nghĩa phương pháp luận", level=2)
    add_plain_paragraph(
        doc,
        "Mọi sự vật đều tồn tại trong sự thống nhất giữa mặt chất và mặt lượng. Khi lượng biến đổi dần dần trong phạm vi độ, chất của sự vật vẫn giữ trạng thái tương đối ổn định. Chỉ khi lượng tích lũy đạt tới điểm nút, bước nhảy mới diễn ra làm chất cũ mất đi và chất mới ra đời; chất mới lại tạo điều kiện và nhịp điệu mới cho sự biến đổi về lượng ở trình độ cao hơn (Bộ Giáo dục và Đào tạo, 2021).",
    )
    add_bullets(
        doc,
        [
            ("Tôn trọng quá trình tích lũy về lượng: ", "Muốn tạo chuyển biến thật về năng lực phải kiên trì tích lũy kiến thức và thực hành đều đặn, tránh tâm lý chủ quan nóng vội muốn đốt cháy giai đoạn."),
            ("Chủ động thực hiện bước nhảy đúng thời điểm: ", "Khi đã tích lũy đủ nền tảng tới điểm nút, cần mạnh dạn chuyển sang nhiệm vụ khó hơn thay vì duy trì thói quen bảo thủ, trì trệ."),
            ("Chú ý phương thức liên kết yếu tố: ", "Chất mới không chỉ phụ thuộc vào tổng số giờ học mà còn phụ thuộc vào cách sắp xếp kiến thức thành hệ thống."),
        ],
    )

    # 5. Chương 2
    add_heading_numbered(
        doc,
        "CHƯƠNG 2. VẬN DỤNG VÀO PHƯƠNG PHÁP TỰ HỌC CỦA SINH VIÊN CNTT",
        level=1,
        page_break_before=True,
    )
    add_heading_numbered(doc, "2.1. Thực trạng tích lũy kiến thức của sinh viên hiện nay", level=2)
    add_plain_paragraph(
        doc,
        "Trong bối cảnh đẩy mạnh chuyển đổi số quốc gia được nhấn mạnh tại Văn kiện Đại hội đại biểu toàn quốc lần thứ XIII (Đảng Cộng sản Việt Nam, 2021), yêu cầu đối với nhân lực công nghệ thông tin không dừng ở việc thuộc lý thuyết mà đòi hỏi khả năng tự học suốt đời. Thực tế học tập tại giảng đường cho thấy hai khuynh hướng lệch lạc phổ biến: thứ nhất là tâm lý nóng vội chạy theo nhiều framework mới khi chưa nắm vững cấu trúc dữ liệu cơ bản; thứ hai là thói quen học đối phó chỉ dừng ở bài mẫu có sẵn mà không tự mở rộng bài toán.",
    )

    add_heading_numbered(doc, "2.2. Đề xuất lộ trình tự học tích lũy theo từng điểm nút", level=2)
    add_plain_paragraph(
        doc,
        "Để biến thời gian tự học thành bước nhảy năng lực thực chất, sinh viên nên chia mục tiêu học kỳ thành các chu kỳ tích lũy nhỏ có đầu ra kiểm chứng được. Cách tổ chức một chu kỳ ôn luyện thuật toán cơ bản có thể mô tả gọn bằng cấu trúc kế hoạch kiểm thử hằng tuần như dưới đây:",
    )
    add_code_block(
        doc,
        (
            "# Chu ky tich luy 4 tuan cho mon Phuong phap lap trinh\n"
            "tuan_1_2 = ['cu phap co ban', 'vong lap', 'ham va con tro']\n"
            "tuan_3   = ['mang 1 chieu', 'chuoi ky tu', 'xu ly bien']\n"
            "tuan_4   = ['tong hop bai toan struct', 'tu viet test case']\n"
            "for giai_doan in (tuan_1_2, tuan_3, tuan_4):\n"
            "    print('Hoan thanh moc:', giai_doan)"
        ),
        title="Minh họa cấu trúc chia mốc tích lũy tự học theo tuần (Python)",
        width_cm=15.5,
    )
    add_plain_paragraph(
        doc,
        "Khi hoàn tất các bài tập nhỏ đạt độ chính xác cao, người học nên chủ động tạo bước nhảy bằng cách thực hiện một dự án cá nhân hoặc tham gia bài tập nhóm có quy trình kiểm thử rõ ràng. Việc ghi chép lại các lỗi biên dịch và nguyên nhân gốc sau mỗi buổi thực hành cũng giúp tái cấu trúc phương thức liên kết kiến thức, từ đó củng cố chất mới bền vững hơn.",
        space_before=6,
    )

    # 6. Phần Kết luận
    add_heading_numbered(doc, "PHẦN KẾT LUẬN", level=1, page_break_before=True)
    add_plain_paragraph(
        doc,
        "Bài tiểu luận đã trình bày hệ thống khái niệm chất, lượng, độ, điểm nút, bước nhảy cùng ý nghĩa phương pháp luận của quy luật lượng chất, đồng thời liên hệ trực tiếp vào hoạt động tự học của sinh viên ngành Công nghệ thông tin. Kết quả phân tích cho thấy việc duy trì tích lũy đều đặn kết hợp với lựa chọn đúng thời điểm thực hiện bước nhảy giúp khắc phục hiệu quả tình trạng học dồn và mất gốc kiến thức nền.",
    )
    add_plain_paragraph(
        doc,
        "Do giới hạn dung lượng của một tiểu luận ngắn, bài viết chủ yếu dựa trên tổng hợp lý thuyết và quan sát kinh nghiệm thực hành chứ chưa tiến hành khảo sát định lượng diện rộng. Nhóm tác giả mong nhận được ý kiến góp ý từ giảng viên để hoàn thiện nội dung tốt hơn.",
    )

    # 7. Tài liệu tham khảo (APA 7, 100% nguồn thật đã xác minh)
    add_heading_numbered(doc, "TÀI LIỆU THAM KHẢO", level=1, page_break_before=True)
    add_reference_list(
        doc,
        [
            "Bộ Giáo dục và Đào tạo. (2021). *Giáo trình Triết học Mác - Lênin (Dành cho bậc đại học hệ không chuyên lý luận chính trị)*. NXB Chính trị quốc gia Sự thật.",
            "Đảng Cộng sản Việt Nam. (2021). *Văn kiện Đại hội đại biểu toàn quốc lần thứ XIII* (Tập I). NXB Chính trị quốc gia Sự thật.",
        ],
    )

    doc.save(out_path)
    sanitize_docx_package(
        out_path,
        author="Nguyễn Văn A",
        title="Tiểu luận mẫu - Vận dụng quy luật lượng chất vào phương pháp tự học",
        subject="Triết học Mác - Lênin",
        total_time_minutes=145,
        revision=9,
    )
    return out_path


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="Dựng tệp tiểu luận mẫu bằng docx_helpers.py.")
    parser.add_argument("--out", default=DEFAULT_OUT, help="Đường dẫn tệp .docx đầu ra.")
    args = parser.parse_args()
    out = build_sample_essay(args.out)
    print(f"[GENERATED] {out}")


if __name__ == "__main__":
    main()
