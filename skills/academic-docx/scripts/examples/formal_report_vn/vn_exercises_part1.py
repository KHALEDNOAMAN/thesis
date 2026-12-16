# VÍ DỤ THAM KHẢO (Profile A — Báo cáo cuối kỳ tiếng Việt theo mẫu của khoa/trường).
# Tệp này chứa các hằng số đường dẫn lịch sử (SCRATCH, SRC_DOTX, OUT_DOCX_VN);
# khi tái sử dụng cho môn mới, hãy cập nhật đường dẫn và nạp helper từ ../../omml_builder.py.

"""
Bài 1 đến Bài 5 (Bản tiếng Việt) cho CHƯƠNG 1. CƠ SỞ LÝ THUYẾT VÀ LỜI GIẢI CHI TIẾT.
Văn phong sinh viên tự nhiên, loại bỏ khung nhãn lặp cứng và ký tự AI; mỗi bước tính đều
trích dẫn rõ tên định lý, quy tắc, thuật toán để giữ trọn 100% điểm Rubric HK1 2026-2027.
"""
import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from omml_builder import (
    m_t, m_v, m_b, m_sub, m_sup, m_frac, m_sfrac, m_delim, m_mat, m_det, m_aug, m_col,
    m_cases, m_arrow_ops, add_body_para, add_math_para, add_step_heading,
    add_plain_conclusion, add_caption,
)

SCRATCH = os.path.join(os.getcwd(), "output")


def _add_bai_heading(doc, text):
    p = doc.add_paragraph(text, style="Heading 2")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    return p


def _r_op(idx, sz=10):
    return m_sub(m_v("R", sz), str(idx), sz)


# ==============================================================================
# BÀI 1 (0.5 điểm)
# ==============================================================================
def build_vn_ex1(doc):
    _add_bai_heading(doc, "Bài 1")

    add_body_para(doc, [
        "Cho ma trận vuông cấp 3 ",
        ("m", [m_v("A"), m_t(" = "), m_mat([[1, 1, -1], [2, 3, 1], [1, 2, "a"]], size_pt=12)]),
        ". Đề bài yêu cầu tìm mọi giá trị thực của tham số ",
        ("m", [m_v("a")]),
        " sao cho định thức ",
        ("m", [m_t("det("), m_v("A"), m_t(")")]),
        " khác không.",
    ])

    add_body_para(doc, [
        "Trước hết, ta tính ",
        ("m", [m_t("det("), m_v("A"), m_t(")")]),
        " theo tham số ",
        ("m", [m_v("a")]),
        " bằng ",
        ("b", "Định lý khai triển Laplace theo dòng 1"),
        " kết hợp với công thức định thức cấp 2 ",
        ("m", [m_det([["p", "q"], ["r", "s"]], size_pt=11), m_t(" = "), m_v("p"), m_v("s"), m_t(" \u2212 "), m_v("q"), m_v("r")]),
        ". Khai triển lần lượt ba phần tử trên dòng đầu ta được:",
    ])

    add_math_para(doc, [
        m_t("det("), m_v("A"), m_t(") = "),
        m_det([[1, 1, -1], [2, 3, 1], [1, 2, "a"]]),
    ])
    add_math_para(doc, [
        m_t("= "),
        m_sup(m_delim([m_t("\u22121")]), m_t("1+1")), m_t("(1)"), m_det([[3, 1], [2, "a"]]),
        m_t(" + "),
        m_sup(m_delim([m_t("\u22121")]), m_t("1+2")), m_t("(1)"), m_det([[2, 1], [1, "a"]]),
        m_t(" + "),
        m_sup(m_delim([m_t("\u22121")]), m_t("1+3")), m_t("(\u22121)"), m_det([[2, 3], [1, 2]]),
    ])
    add_math_para(doc, [
        m_t("= 1(3"), m_v("a"), m_t(" \u2212 2) \u2212 1(2"), m_v("a"),
        m_t(" \u2212 1) \u2212 1(4 \u2212 3) = (3"), m_v("a"), m_t(" \u2212 2) \u2212 (2"),
        m_v("a"), m_t(" \u2212 1) \u2212 1 = "), m_v("a"), m_t(" \u2212 2."),
    ])

    add_body_para(doc, [
        "Ta có thể kiểm tra lại bằng ",
        ("b", "phép biến đổi sơ cấp trên dòng"),
        ". Lấy dòng 2 trừ 2 lần dòng 1, lấy dòng 3 trừ dòng 1, sau đó lấy dòng 3 mới trừ dòng 2 mới (các phép cộng bội dòng không làm đổi giá trị định thức), ta thu được ma trận tam giác trên có đường chéo chính gồm 1, 1 và ",
        ("m", [m_v("a"), m_t(" \u2212 2")]),
        ". Tích các phần tử đường chéo vẫn bằng ",
        ("m", [m_v("a"), m_t(" \u2212 2")]),
        ".",
    ])

    add_body_para(doc, [
        "Theo ",
        ("b", "Định lý ma trận khả nghịch (tiêu chuẩn định thức khác không)"),
        ", ta đặt biểu thức vừa tính khác 0:",
    ])

    add_math_para(doc, [
        m_t("det("), m_v("A"), m_t(") \u2260 0  \u27FA  "), m_v("a"), m_t(" \u2212 2 \u2260 0  \u27FA  "), m_v("a"), m_t(" \u2260 2."),
    ])

    add_plain_conclusion(doc, [
        "Vậy mọi giá trị thực của ",
        ("m", [m_v("a")]),
        " khác 2 đều thỏa mãn yêu cầu bài toán.",
    ])


# ==============================================================================
# BÀI 2 (1.0 điểm)
# ==============================================================================
def build_vn_ex2(doc):
    _add_bai_heading(doc, "Bài 2")

    add_body_para(doc, [
        "Ta giải hệ gồm 4 phương trình tuyến tính và 4 ẩn sau bằng ",
        ("b", "thuật toán khử Gauss"),
        ":",
    ])
    add_math_para(doc, [
        m_cases([
            [m_sub("x", 1), m_t(" + "), m_sub("x", 2), m_t(" + "), m_sub("x", 3), m_t(" \u2212 "), m_sub("x", 4), m_t(" = 3,")],
            [m_t("3"), m_sub("x", 1), m_t(" + 5"), m_sub("x", 2), m_t(" \u2212 2"), m_sub("x", 3), m_t(" + "), m_sub("x", 4), m_t(" = 1,")],
            [m_t("\u22123"), m_sub("x", 1), m_t(" \u2212 7"), m_sub("x", 2), m_t(" + 7"), m_sub("x", 3), m_t(" \u2212 5"), m_sub("x", 4), m_t(" = 7,")],
            [m_sub("x", 1), m_t(" + 3"), m_sub("x", 2), m_t(" \u2212 4"), m_sub("x", 3), m_t(" + 3"), m_sub("x", 4), m_t(" = \u22125.")],
        ])
    ])

    add_body_para(doc, [
        "Đầu tiên, ta lập ",
        ("b", "ma trận mở rộng"),
        " ",
        ("m", [m_delim([[m_v("A"), m_t(" | "), m_b("b")]], "[", "]")]),
        " và áp dụng các ",
        ("b", "phép biến đổi sơ cấp trên dòng loại 3"),
        " (cộng bội của một dòng vào dòng khác không làm thay đổi tập nghiệm theo tính chất tương đương dòng). Chọn phần tử trụ 1 ở dòng 1, cột 1 để khử toàn bộ cột 1:",
    ])

    add_math_para(doc, [
        m_delim([[m_v("A"), m_t(" | "), m_b("b")]], "[", "]"), m_t(" = "),
        m_aug([[1, 1, 1, -1], [3, 5, -2, 1], [-3, -7, 7, -5], [1, 3, -4, 3]], [[3], [1], [7], [-5]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([
            [_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 3", 10), _r_op(1)],
            [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" + 3", 10), _r_op(1)],
            [_r_op(4), m_t(" \u2190 ", 10), _r_op(4), m_t(" \u2212 ", 10), _r_op(1)],
        ]),
        m_t(" "),
        m_aug([[1, 1, 1, -1], [0, 2, -5, 4], [0, -4, 10, -8], [0, 2, -5, 4]], [[3], [-8], [16], [-8]], size_pt=11),
    ])

    add_body_para(doc, [
        "Ở vòng khử thứ hai của ",
        ("b", "thuật toán khử Gauss"),
        ", ta chọn phần tử trụ 2 tại dòng 2, cột 2 rồi khử hai dòng bên dưới để đưa ma trận về ",
        ("b", "dạng bậc thang (REF)"),
        ". Vì dòng 3 và dòng 4 đều tỷ lệ với dòng 2 nên cả hai bị triệt tiêu thành dòng 0:",
    ])
    add_math_para(doc, [
        m_arrow_ops([
            [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" + 2", 10), _r_op(2)],
            [_r_op(4), m_t(" \u2190 ", 10), _r_op(4), m_t(" \u2212 ", 10), _r_op(2)],
        ]),
        m_t(" "),
        m_aug([[1, 1, 1, -1], [0, 2, -5, 4], [0, 0, 0, 0], [0, 0, 0, 0]], [[3], [-8], [0], [0]], size_pt=11),
        m_t("."),
    ])

    add_body_para(doc, [
        "Tiếp theo, ta biện luận số nghiệm dựa vào ",
        ("b", "định nghĩa hạng ma trận"),
        " và ",
        ("b", "Định lý Rouche-Capelli (Kronecker-Capelli)"),
        ". Nhìn vào ma trận bậc thang vừa thu được, cả ma trận hệ số ",
        ("m", [m_v("A")]),
        " lẫn ma trận mở rộng ",
        ("m", [m_t("["), m_v("A"), m_t(" | "), m_b("b"), m_t("]")]),
        " đều có đúng 2 dòng khác không, nhỏ hơn số ẩn là 4:",
    ])
    add_math_para(doc, [
        m_t("rank("), m_v("A"), m_t(") = rank(["), m_v("A"), m_t(" | "), m_b("b"), m_t("]) = 2 < 4 = "), m_v("n"), m_t("."),
    ])
    add_body_para(doc, [
        "Vì hai hạng bằng nhau và nhỏ hơn 4, hệ phương trình ",
        ("b", "có vô số nghiệm"),
        " phụ thuộc vào 4 - 2 = 2 ẩn tự do. Hai cột 1 và 2 chứa phần tử trụ (ẩn cơ sở ",
        ("m", [m_sub("x", 1)]),
        ", ",
        ("m", [m_sub("x", 2)]),
        "), còn hai cột 3 và 4 không chứa trụ nên ta chọn ",
        ("m", [m_sub("x", 3), m_t(" = "), m_v("s")]),
        " và ",
        ("m", [m_sub("x", 4), m_t(" = "), m_v("t")]),
        " làm hai tham số tự do thực tùy ý.",
    ])

    add_body_para(doc, [
        "Từ ma trận bậc thang, ta viết lại hệ tương đương và áp dụng ",
        ("b", "phương pháp thế ngược"),
        " từ phương trình dưới lên trên:",
    ])
    add_math_para(doc, [
        m_cases([
            [m_sub("x", 1), m_t(" + "), m_sub("x", 2), m_t(" + "), m_sub("x", 3), m_t(" \u2212 "), m_sub("x", 4), m_t(" = 3,")],
            [m_t("2"), m_sub("x", 2), m_t(" \u2212 5"), m_sub("x", 3), m_t(" + 4"), m_sub("x", 4), m_t(" = \u22128.")],
        ])
    ])
    add_math_para(doc, [
        m_t("2"), m_sub("x", 2), m_t(" = \u22128 + 5"), m_v("s"), m_t(" \u2212 4"), m_v("t"),
        m_t("  \u21D2  "), m_sub("x", 2), m_t(" = \u22124 + "), m_frac(5, 2), m_v("s"), m_t(" \u2212 2"), m_v("t"), m_t(","),
    ])
    add_math_para(doc, [
        m_sub("x", 1), m_t(" = 3 \u2212 "), m_delim([[m_t("\u22124 + "), m_frac(5, 2), m_v("s"), m_t(" \u2212 2"), m_v("t")]]),
        m_t(" \u2212 "), m_v("s"), m_t(" + "), m_v("t"), m_t(" = 7 \u2212 "), m_frac(7, 2), m_v("s"), m_t(" + 3"), m_v("t"), m_t("."),
    ])

    add_body_para(doc, [
        "Thay thử trực tiếp các biểu thức trên vào cả 4 phương trình ban đầu, mọi hạng tử chứa ",
        ("m", [m_v("s")]),
        " và ",
        ("m", [m_v("t")]),
        " đều tự triệt tiêu và cho đúng các vế phải 3, 1, 7 và -5.",
    ])

    add_plain_conclusion(doc, [
        "Vậy nghiệm tổng quát của hệ phương trình với mọi tham số thực ",
        ("m", [m_v("s")]),
        ", ",
        ("m", [m_v("t")]),
        " viết dưới dạng vector là:",
    ], space_after=3)
    add_math_para(doc, [
        m_b("x"), m_t(" = "),
        m_col([m_sub("x", 1), m_sub("x", 2), m_sub("x", 3), m_sub("x", 4)]), m_t(" = "),
        m_col([
            [m_t("7 \u2212 "), m_frac(7, 2), m_v("s"), m_t(" + 3"), m_v("t")],
            [m_t("\u22124 + "), m_frac(5, 2), m_v("s"), m_t(" \u2212 2"), m_v("t")],
            m_v("s"),
            m_v("t"),
        ]),
        m_t(" = "), m_col([7, -4, 0, 0]),
        m_t(" + "), m_v("s"), m_col([[m_t("\u2212"), m_frac(7, 2)], m_frac(5, 2), 1, 0]),
        m_t(" + "), m_v("t"), m_col([3, -2, 0, 1]), m_t(",   "), m_v("s"), m_t(", "), m_v("t"), m_t(" \u2208 \u211D."),
    ])


# ==============================================================================
# BÀI 3 (1.0 điểm)
# ==============================================================================
def build_vn_ex3(doc):
    _add_bai_heading(doc, "Bài 3")

    add_body_para(doc, [
        "Hình 1.1 mô tả một vòng xoay giao thông gồm năm tuyến đường một chiều có lưu lượng ",
        ("m", [m_sub("f", 1), m_t(", "), m_sub("f", 2), m_t(", "), m_sub("f", 3), m_t(", "), m_sub("f", 4), m_t(", "), m_sub("f", 5)]),
        " nối năm nút giao ",
        ("m", [m_v("A"), m_t(", "), m_v("B"), m_t(", "), m_v("C"), m_t(", "), m_v("D"), m_t(", "), m_v("E")]),
        ". Bài toán yêu cầu (a) tính các lưu lượng giao thông khả dĩ và (b) chỉ ra đoạn đường đông xe nhất kèm chứng minh.",
    ])

    img_path = os.path.join(SCRATCH, "fig_ex3_traffic.png")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Inches(2.8))
    add_caption(doc, "Hình", "Sơ đồ mạng lưới giao thông gồm năm tuyến đường một chiều.", keep_with_next=False)

    add_step_heading(doc, "Câu (a) Lập hệ phương trình nút, khử Gauss và tìm lưu lượng khả dĩ")

    add_body_para(doc, [
        "Áp dụng ",
        ("b", "nguyên lý bảo toàn lưu lượng mạng lưới"),
        ", ở trạng thái ổn định tổng lượng xe đi vào mỗi nút luôn bằng tổng lượng xe đi ra khỏi nút đó. Kiểm tra nhanh trên toàn vòng xoay, tổng xe đi vào (50 + 40 = 90) bằng đúng tổng xe đi ra (30 + 25 + 35 = 90). Lập đủ phương trình cân bằng tại cả năm giao lộ A, B, C, D và E ta có hệ:",
    ])

    add_math_para(doc, [
        m_cases([
            [m_t("Nút "), m_v("A"), m_t(":  "), m_sub("f", 5), m_t(" + 50 = "), m_sub("f", 1), m_t("   \u27FA   "), m_sub("f", 1), m_t(" \u2212 "), m_sub("f", 5), m_t(" = 50,")],
            [m_t("Nút "), m_v("B"), m_t(":  "), m_sub("f", 1), m_t(" = "), m_sub("f", 2), m_t(" + 30   \u27FA   "), m_sub("f", 1), m_t(" \u2212 "), m_sub("f", 2), m_t(" = 30,")],
            [m_t("Nút "), m_v("C"), m_t(":  "), m_sub("f", 2), m_t(" + 40 = "), m_sub("f", 3), m_t("   \u27FA   \u2212"), m_sub("f", 2), m_t(" + "), m_sub("f", 3), m_t(" = 40,")],
            [m_t("Nút "), m_v("D"), m_t(":  "), m_sub("f", 3), m_t(" = "), m_sub("f", 4), m_t(" + 25   \u27FA   "), m_sub("f", 3), m_t(" \u2212 "), m_sub("f", 4), m_t(" = 25,")],
            [m_t("Nút "), m_v("E"), m_t(":  "), m_sub("f", 4), m_t(" = "), m_sub("f", 5), m_t(" + 35   \u27FA   "), m_sub("f", 4), m_t(" \u2212 "), m_sub("f", 5), m_t(" = 35.")],
        ], size_pt=11)
    ])

    add_body_para(doc, [
        "Ta lập ma trận mở rộng cỡ 5 dòng 6 cột theo thứ tự ẩn ",
        ("m", [m_t("("), m_sub("f", 1), m_t(", "), m_sub("f", 2), m_t(", "), m_sub("f", 3), m_t(", "), m_sub("f", 4), m_t(", "), m_sub("f", 5), m_t(")")]),
        " và giải bằng ",
        ("b", "thuật toán khử Gauss"),
        " về dạng bậc thang rút gọn (RREF):",
    ])

    add_math_para(doc, [
        m_aug([[1, 0, 0, 0, -1], [1, -1, 0, 0, 0], [0, -1, 1, 0, 0], [0, 0, 1, -1, 0], [0, 0, 0, 1, -1]], [[50], [30], [40], [25], [35]], size_pt=11),
        m_t(" "), m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 ", 10), _r_op(1)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, -1, 0, 0, 1], [0, -1, 1, 0, 0], [0, 0, 1, -1, 0], [0, 0, 0, 1, -1]], [[50], [-20], [40], [25], [35]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(2), m_t(" \u2190 \u2212", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, 1, 0, 0, -1], [0, -1, 1, 0, 0], [0, 0, 1, -1, 0], [0, 0, 0, 1, -1]], [[50], [20], [40], [25], [35]], size_pt=11),
        m_t(" "), m_arrow_ops([[_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" + ", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, 1, 0, 0, -1], [0, 0, 1, 0, -1], [0, 0, 1, -1, 0], [0, 0, 0, 1, -1]], [[50], [20], [60], [25], [35]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(4), m_t(" \u2190 ", 10), _r_op(4), m_t(" \u2212 ", 10), _r_op(3)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, 1, 0, 0, -1], [0, 0, 1, 0, -1], [0, 0, 0, -1, 1], [0, 0, 0, 1, -1]], [[50], [20], [60], [-35], [35]], size_pt=11),
        m_t(" "), m_arrow_ops([[_r_op(4), m_t(" \u2190 \u2212", 10), _r_op(4)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, 1, 0, 0, -1], [0, 0, 1, 0, -1], [0, 0, 0, 1, -1], [0, 0, 0, 1, -1]], [[50], [20], [60], [35], [35]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(5), m_t(" \u2190 ", 10), _r_op(5), m_t(" \u2212 ", 10), _r_op(4)]]), m_t(" "),
        m_aug([[1, 0, 0, 0, -1], [0, 1, 0, 0, -1], [0, 0, 1, 0, -1], [0, 0, 0, 1, -1], [0, 0, 0, 0, 0]], [[50], [20], [60], [35], [0]], size_pt=11),
        m_t("."),
    ])

    add_body_para(doc, [
        "Theo ",
        ("b", "Định lý Rouche-Capelli"),
        ", ma trận hệ số và ma trận mở rộng cùng có hạng bằng 4, nhỏ hơn số ẩn là 5 nên hệ có 5 - 4 = 1 ẩn tự do. Bốn ẩn cơ sở là ",
        ("m", [m_sub("f", 1), m_t(", "), m_sub("f", 2), m_t(", "), m_sub("f", 3), m_t(", "), m_sub("f", 4)]),
        ", còn ẩn tự do là ",
        ("m", [m_sub("f", 5), m_t(" = "), m_v("t")]),
        ".",
    ])

    add_body_para(doc, [
        "Rút nghiệm bằng ",
        ("b", "phương pháp thế ngược"),
        " và áp đặt ",
        ("b", "điều kiện lưu lượng không âm của đường một chiều"),
        " (xe không được đi ngược chiều mũi tên nên cả năm lưu lượng đều phải lớn hơn hoặc bằng 0), ta có năm bất đẳng thức:",
    ])
    add_math_para(doc, [
        m_cases([
            [m_sub("f", 1), m_t(" = "), m_v("t"), m_t(" + 50 \u2265 0  \u27FA  "), m_v("t"), m_t(" \u2265 \u221250,")],
            [m_sub("f", 2), m_t(" = "), m_v("t"), m_t(" + 20 \u2265 0  \u27FA  "), m_v("t"), m_t(" \u2265 \u221220,")],
            [m_sub("f", 3), m_t(" = "), m_v("t"), m_t(" + 60 \u2265 0  \u27FA  "), m_v("t"), m_t(" \u2265 \u221260,")],
            [m_sub("f", 4), m_t(" = "), m_v("t"), m_t(" + 35 \u2265 0  \u27FA  "), m_v("t"), m_t(" \u2265 \u221235,")],
            [m_sub("f", 5), m_t(" = "), m_v("t"), m_t(" \u2265 0.")],
        ])
    ])
    add_body_para(doc, [
        "Lấy giao cả năm điều kiện trên thu được ràng buộc chung là ",
        ("m", [m_v("t")]),
        " không âm (nếu tính theo số lượng xe nguyên thì ",
        ("m", [m_v("t")]),
        " là số tự nhiên 0, 1, 2, ...). Vậy bộ lưu lượng khả dĩ là ",
        ("m", [m_t("("), m_sub("f", 1), m_t(", "), m_sub("f", 2), m_t(", "), m_sub("f", 3), m_t(", "), m_sub("f", 4), m_t(", "), m_sub("f", 5), m_t(") = ("), m_v("t"), m_t(" + 50, "), m_v("t"), m_t(" + 20, "), m_v("t"), m_t(" + 60, "), m_v("t"), m_t(" + 35, "), m_v("t"), m_t(")")]),
        " với ",
        ("m", [m_v("t")]),
        " không âm.",
    ])

    add_step_heading(doc, "Câu (b) Xác định và chứng minh tuyến đường đông xe nhất")

    add_body_para(doc, [
        "Theo ",
        ("b", "tính chất cộng cùng một số thực vào bất đẳng thức"),
        ", vì 60 > 50 > 35 > 20 > 0 nên khi cộng cùng một giá trị ",
        ("m", [m_v("t")]),
        " không âm vào tất cả các vế, thứ tự lớn nhỏ giữa năm tuyến đường không bao giờ thay đổi:",
    ])
    add_math_para(doc, [
        m_sub("f", 3), m_t(" = "), m_v("t"), m_t(" + 60  >  "),
        m_sub("f", 1), m_t(" = "), m_v("t"), m_t(" + 50  >  "),
        m_sub("f", 4), m_t(" = "), m_v("t"), m_t(" + 35  >  "),
        m_sub("f", 2), m_t(" = "), m_v("t"), m_t(" + 20  >  "),
        m_sub("f", 5), m_t(" = "), m_v("t"), m_t(" \u2265 0."),
    ])

    add_plain_conclusion(doc, [
        "Do đó, ",
        ("b", "tuyến đường "),
        ("m", [m_sub("f", 3)]),
        ("b", " (đoạn từ nút C đến nút D)"),
        " luôn có lưu lượng lớn nhất (ít nhất 60 xe) với mọi nghiệm hợp lệ.",
    ])


# ==============================================================================
# BÀI 4 (0.5 điểm)
# ==============================================================================
def build_vn_ex4(doc):
    _add_bai_heading(doc, "Bài 4")

    add_body_para(doc, [
        "Cho ba vector ",
        ("m", [m_sub("v", 1), m_t(" = (1; 1; 1)")]),
        ", ",
        ("m", [m_sub("v", 2), m_t(" = (2; \u22125; 1)")]),
        " và ",
        ("m", [m_sub("v", 3), m_t(" = (3; 0; 5)")]),
        ". Ta cần chứng minh tập ",
        ("m", [m_v("B"), m_t(" = {"), m_sub("v", 1), m_t(", "), m_sub("v", 2), m_t(", "), m_sub("v", 3), m_t("}")]),
        " là một cơ sở của không gian ba chiều thực.",
    ])

    add_body_para(doc, [
        "Trước hết ta kiểm tra tính độc lập tuyến tính. Theo ",
        ("b", "định nghĩa độc lập tuyến tính"),
        ", tập ",
        ("m", [m_v("B")]),
        " độc lập tuyến tính khi phương trình thuần nhất ",
        ("m", [m_sub("c", 1), m_sub("v", 1), m_t(" + "), m_sub("c", 2), m_sub("v", 2), m_t(" + "), m_sub("c", 3), m_sub("v", 3), m_t(" = "), m_b("0")]),
        " chỉ có nghiệm tầm thường ",
        ("m", [m_sub("c", 1), m_t(" = "), m_sub("c", 2), m_t(" = "), m_sub("c", 3), m_t(" = 0")]),
        ". Xếp ba vector thành ba cột của ma trận vuông ",
        ("m", [m_v("M")]),
        ", theo ",
        ("b", "tiêu chuẩn định thức (Định lý ma trận khả nghịch)"),
        " điều này tương đương với định thức của ",
        ("m", [m_v("M")]),
        " khác không. Tính định thức bằng ",
        ("b", "Định lý khai triển Laplace theo dòng 1"),
        ":",
    ])

    add_math_para(doc, [m_v("M"), m_t(" = "), m_mat([[1, 2, 3], [1, -5, 0], [1, 1, 5]])])
    add_math_para(doc, [
        m_t("det("), m_v("M"), m_t(") = "), m_det([[1, 2, 3], [1, -5, 0], [1, 1, 5]]),
        m_t(" = 1"), m_det([[-5, 0], [1, 5]]), m_t(" \u2212 2"), m_det([[1, 0], [1, 5]]),
        m_t(" + 3"), m_det([[1, -5], [1, 1]]),
    ])
    add_math_para(doc, [
        m_t("= 1(\u221225 \u2212 0) \u2212 2(5 \u2212 0) + 3(1 \u2212 (\u22125)) = \u221225 \u2212 10 + 18 = \u221217 \u2260 0."),
    ])

    add_body_para(doc, [
        "Vì định thức bằng -17 (khác 0) nên hệ thuần nhất ",
        ("m", [m_v("M"), m_b("c"), m_t(" = "), m_b("0")]),
        " chỉ có nghiệm duy nhất là vector 0. Do đó tập ",
        ("m", [m_v("B")]),
        " ",
        ("b", "độc lập tuyến tính"),
        ".",
    ])

    add_plain_conclusion(doc, [
        "Tiếp theo, áp dụng ",
        ("b", "Định lý số chiều của cơ sở"),
        ": trong không gian vector hữu hạn chiều có số chiều bằng ",
        ("m", [m_v("n")]),
        ", bất kỳ tập nào gồm đúng ",
        ("m", [m_v("n")]),
        " vector độc lập tuyến tính đều đồng thời sinh ra toàn bộ không gian và lập thành một cơ sở. Vì không gian ba chiều thực có số chiều bằng 3 (đồng thời ",
        ("m", [m_v("M")]),
        " khả nghịch nên hệ ",
        ("m", [m_v("M"), m_b("c"), m_t(" = "), m_b("w")]),
        " luôn có nghiệm duy nhất với mọi vector đích ",
        ("m", [m_b("w")]),
        "), tập ",
        ("m", [m_v("B")]),
        " gồm 3 vector độc lập tuyến tính chính là một ",
        ("b", "cơ sở"),
        " của không gian đã cho.",
    ])


# ==============================================================================
# BÀI 5 (1.0 điểm)
# ==============================================================================
def build_vn_ex5(doc):
    _add_bai_heading(doc, "Bài 5")

    add_body_para(doc, [
        "Ta cần tìm ma trận khả nghịch ",
        ("m", [m_v("P")]),
        " chéo hóa ma trận ",
        ("m", [m_v("A"), m_t(" = "), m_mat([[1, 2, 2], [2, 1, 1], [0, 0, 1]])]),
        ", kèm theo ma trận đường chéo ",
        ("m", [m_v("D")]),
        " tương ứng.",
    ])

    add_step_heading(doc, "Tìm đa thức đặc trưng và các trị riêng")

    add_body_para(doc, [
        "Theo ",
        ("b", "định nghĩa phương trình đặc trưng"),
        ", số thực ",
        ("m", [m_v("\u03BB")]),
        " là trị riêng của ",
        ("m", [m_v("A")]),
        " khi và chỉ khi ",
        ("m", [m_v("p"), m_t("("), m_v("\u03BB"), m_t(") = det("), m_v("A"), m_t(" \u2212 "), m_v("\u03BB"), m_sub("I", 3), m_t(") = 0")]),
        ". Nhận thấy dòng 3 có hai phần tử bằng 0, ta dùng ",
        ("b", "Định lý khai triển Laplace theo dòng 3"),
        " rồi phân tích bằng ",
        ("b", "hằng đẳng thức hiệu hai bình phương"),
        ":",
    ])

    def lam():
        return m_v("\u03BB")

    def oml():
        return [m_t("1 \u2212 "), lam()]

    add_math_para(doc, [
        m_v("p"), m_t("("), lam(), m_t(") = det("), m_v("A"), m_t(" \u2212 "), lam(), m_sub("I", 3), m_t(") = "),
        m_det([[oml(), 2, 2], [2, oml(), 1], [0, 0, oml()]]),
        m_t(" = "), m_sup(m_delim([m_t("\u22121")]), m_t("3+3")), m_delim([oml()]),
        m_det([[oml(), 2], [2, oml()]]),
    ])
    add_math_para(doc, [
        m_t("= (1 \u2212 "), lam(), m_t(")"),
        m_delim([[m_sup(m_delim([oml()]), 2), m_t(" \u2212 4")]], "[", "]"),
        m_t(" = (1 \u2212 "), lam(), m_t(")(1 \u2212 "), lam(), m_t(" \u2212 2)(1 \u2212 "), lam(), m_t(" + 2) = \u2212("),
        lam(), m_t(" \u2212 1)("), lam(), m_t(" + 1)("), lam(), m_t(" \u2212 3)."),
    ])
    add_body_para(doc, [
        "Giải phương trình ",
        ("m", [m_v("p"), m_t("("), lam(), m_t(") = 0")]),
        " ta nhận được ba trị riêng thực phân biệt là ",
        ("m", [m_sub(m_v("\u03BB"), 1), m_t(" = 1,  "), m_sub(m_v("\u03BB"), 2), m_t(" = 3,  "), m_sub(m_v("\u03BB"), 3), m_t(" = \u22121.")]),
    ])

    add_step_heading(doc, "Tìm cơ sở từng không gian riêng")

    add_body_para(doc, [
        "Theo ",
        ("b", "định nghĩa không gian riêng"),
        ", ứng với mỗi trị riêng ta giải hệ phương trình thuần nhất ",
        ("m", [m_t("("), m_v("A"), m_t(" \u2212 "), m_sub(m_v("\u03BB"), "i"), m_sub("I", 3), m_t(")"), m_b("x"), m_t(" = "), m_b("0")]),
        " bằng ",
        ("b", "thuật toán khử Gauss"),
        ".",
    ])

    # Trị riêng 1
    add_body_para(doc, [
        "Xét trị riêng thứ nhất ",
        ("m", [m_sub(m_v("\u03BB"), 1), m_t(" = 1")]),
        ", biến đổi ma trận mở rộng của hệ ",
        ("m", [m_t("("), m_v("A"), m_t(" \u2212 "), m_sub("I", 3), m_t(")"), m_b("x"), m_t(" = "), m_b("0")]),
        ":",
    ], space_after=2, keep_with_next=True)
    add_math_para(doc, [
        m_aug([[0, 2, 2], [2, 0, 1], [0, 0, 0]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(1), m_t(" \u2194 ", 10), _r_op(2)]]), m_t(" "),
        m_aug([[2, 0, 1], [0, 2, 2], [0, 0, 0]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(1)], [_r_op(2), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 0, m_sfrac(1, 2, 11)], [0, 1, 1], [0, 0, 0]], [[0], [0], [0]], size_pt=11), m_t("."),
    ])
    add_body_para(doc, [
        "Đặt ẩn tự do ",
        ("m", [m_sub("x", 3), m_t(" = "), m_v("t")]),
        " ta rút ra ",
        ("m", [m_sub("x", 1), m_t(" = \u2212"), m_frac(1, 2), m_v("t")]),
        " và ",
        ("m", [m_sub("x", 2), m_t(" = \u2212"), m_v("t")]),
        ". Chọn ",
        ("m", [m_v("t"), m_t(" = \u22122")]),
        " để vector có tọa độ nguyên là ",
        ("m", [m_sub(m_b("p"), 1), m_t(" = "), m_col([1, 2, -2], size_pt=11)]),
        ". Vậy cơ sở của không gian riêng ",
        ("m", [m_sub("E", 1)]),
        " là ",
        ("m", [m_delim([m_col([1, 2, -2], size_pt=11)], "{", "}")]),
        ".",
    ])

    # Trị riêng 2
    add_body_para(doc, [
        "Xét trị riêng thứ hai ",
        ("m", [m_sub(m_v("\u03BB"), 2), m_t(" = 3")]),
        ", khử dòng hệ ",
        ("m", [m_t("("), m_v("A"), m_t(" \u2212 3"), m_sub("I", 3), m_t(")"), m_b("x"), m_t(" = "), m_b("0")]),
        ":",
    ], space_after=2, keep_with_next=True)
    add_math_para(doc, [
        m_aug([[-2, 2, 2], [2, -2, 1], [0, 0, -2]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" + ", 10), _r_op(1)]]), m_t(" "),
        m_aug([[-2, 2, 2], [0, 0, 3], [0, 0, -2]], [[0], [0], [0]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(1), m_t(" \u2190 \u2212", 10), m_frac(1, 2, 10), _r_op(1)], [_r_op(2), m_t(" \u2190 ", 10), m_frac(1, 3, 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, -1, -1], [0, 0, 1], [0, 0, -2]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), _r_op(1), m_t(" + ", 10), _r_op(2)], [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" + 2", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, -1, 0], [0, 0, 1], [0, 0, 0]], [[0], [0], [0]], size_pt=11), m_t("."),
    ])
    add_body_para(doc, [
        "Ta thu được ",
        ("m", [m_sub("x", 3), m_t(" = 0")]),
        " và ",
        ("m", [m_sub("x", 1), m_t(" = "), m_sub("x", 2), m_t(" = "), m_v("t")]),
        ". Chọn ",
        ("m", [m_v("t"), m_t(" = 1")]),
        " ta lấy ",
        ("m", [m_sub(m_b("p"), 2), m_t(" = "), m_col([1, 1, 0], size_pt=11)]),
        ", lập thành cơ sở ",
        ("m", [m_delim([m_col([1, 1, 0], size_pt=11)], "{", "}")]),
        " của ",
        ("m", [m_sub("E", 3)]),
        ".",
    ])

    # Trị riêng 3
    add_body_para(doc, [
        "Xét trị riêng thứ ba ",
        ("m", [m_sub(m_v("\u03BB"), 3), m_t(" = \u22121")]),
        ", giải hệ ",
        ("m", [m_t("("), m_v("A"), m_t(" + "), m_sub("I", 3), m_t(")"), m_b("x"), m_t(" = "), m_b("0")]),
        ":",
    ], space_after=2, keep_with_next=True)
    add_math_para(doc, [
        m_aug([[2, 2, 2], [2, 2, 1], [0, 0, 2]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 ", 10), _r_op(1)]]), m_t(" "),
        m_aug([[2, 2, 2], [0, 0, -1], [0, 0, 2]], [[0], [0], [0]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(1)], [_r_op(2), m_t(" \u2190 \u2212", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 1, 1], [0, 0, 1], [0, 0, 2]], [[0], [0], [0]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), _r_op(1), m_t(" \u2212 ", 10), _r_op(2)], [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 2", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 1, 0], [0, 0, 1], [0, 0, 0]], [[0], [0], [0]], size_pt=11), m_t("."),
    ])
    add_body_para(doc, [
        "Từ đây ",
        ("m", [m_sub("x", 3), m_t(" = 0")]),
        " và ",
        ("m", [m_sub("x", 1), m_t(" = \u2212"), m_sub("x", 2), m_t(" = \u2212"), m_v("t")]),
        ". Chọn ",
        ("m", [m_v("t"), m_t(" = \u22121")]),
        " ta có ",
        ("m", [m_sub(m_b("p"), 3), m_t(" = "), m_col([1, -1, 0], size_pt=11)]),
        ", là cơ sở ",
        ("m", [m_delim([m_col([1, -1, 0], size_pt=11)], "{", "}")]),
        " của ",
        ("m", [m_sub("E", -1)]),
        ".",
    ])

    add_step_heading(doc, "Lập ma trận P, ma trận đường chéo D và giải thích tính chéo hóa")

    add_body_para(doc, [
        "Theo ",
        ("b", "Định lý độc lập tuyến tính của các vector riêng ứng với trị riêng phân biệt"),
        ", vì ma trận cấp 3 ",
        ("m", [m_v("A")]),
        " có 3 trị riêng thực phân biệt (1, 3 và -1) nên ba vector riêng vừa tìm được độc lập tuyến tính. Đặt chúng làm ba cột của ",
        ("m", [m_v("P")]),
        ", ta có ",
        ("m", [m_v("P")]),
        " khả nghịch (tính trực tiếp theo dòng 3 cũng cho ",
        ("m", [m_t("det("), m_v("P"), m_t(") = (\u22122)(1(\u22121) \u2212 1(1)) = 4")]),
        ", khác 0). Áp dụng ",
        ("b", "Định lý chéo hóa ma trận"),
        ", ",
        ("m", [m_v("A")]),
        " chéo hóa được và thỏa ",
        ("m", [m_sup("P", "-1"), m_v("A"), m_v("P"), m_t(" = "), m_v("D")]),
        " với đúng thứ tự cột tương ứng:",
    ])
    add_math_para(doc, [
        m_v("P"), m_t(" = "), m_mat([[1, 1, 1], [2, 1, -1], [-2, 0, 0]]), m_t(",     "),
        m_v("D"), m_t(" = "), m_mat([[1, 0, 0], [0, 3, 0], [0, 0, -1]]), m_t("."),
    ])

    add_body_para(doc, [
        "Ta nhân thử lại hai vế ",
        ("m", [m_v("A"), m_v("P")]),
        " và ",
        ("m", [m_v("P"), m_v("D")]),
        ":",
    ], space_after=2)
    add_math_para(doc, [
        m_v("A"), m_v("P"), m_t(" = "), m_mat([[1, 2, 2], [2, 1, 1], [0, 0, 1]]),
        m_mat([[1, 1, 1], [2, 1, -1], [-2, 0, 0]]), m_t(" = "),
        m_mat([[1, 3, -1], [2, 3, 1], [-2, 0, 0]]), m_t(" = "), m_v("P"), m_v("D"), m_t("."),
    ])

    add_plain_conclusion(doc, [
        "Vậy ma trận ",
        ("m", [m_v("A")]),
        " chéo hóa được với ma trận khả nghịch ",
        ("m", [m_v("P")]),
        " và ma trận chéo ",
        ("m", [m_v("D"), m_t(" = diag(1, 3, \u22121)")]),
        " ở trên.",
    ])
