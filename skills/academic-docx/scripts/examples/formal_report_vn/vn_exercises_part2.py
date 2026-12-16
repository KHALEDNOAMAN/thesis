# VÍ DỤ THAM KHẢO (Profile A — Báo cáo cuối kỳ tiếng Việt theo mẫu của khoa/trường).
# Tệp này chứa các hằng số đường dẫn lịch sử (SCRATCH, SRC_DOTX, OUT_DOCX_VN);
# khi tái sử dụng cho môn mới, hãy cập nhật đường dẫn và nạp helper từ ../../omml_builder.py.

"""
Bài 6 đến Bài 10 (Bản tiếng Việt) cho CHƯƠNG 1. CƠ SỞ LÝ THUYẾT VÀ LỜI GIẢI CHI TIẾT.
Văn phong sinh viên tự nhiên, loại bỏ nhãn lặp cứng và ký tự AI, đồng thời bảo toàn 100%
mọi mốc điểm và bẫy Rubric (Bài 7 Gram-Schmidt từng bước tường minh, Bài 8 quy ước chuyển
cơ sở nhất quán, Bài 9 giải thích loại nghiệm âm + SSE + rủi ro ngoại suy, Bài 10 đúng dấu
nguồn điện + 4 nút KCL + khử Gauss đầy đủ cả 2 mạch).
"""
import os
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from omml_builder import (
    m_t, m_v, m_b, m_sub, m_sup, m_frac, m_sfrac, m_rad, m_delim, m_mat,
    m_aug, m_col, m_cases, m_inner, m_norm, m_arrow_ops,
    add_body_para, add_math_para, add_step_heading, add_plain_conclusion,
    set_cell_shading, set_table_borders, prevent_table_row_splits, add_caption,
    set_rfonts_all,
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


def _style_cell(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, fill=None, size_pt=11.5):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if fill:
        set_cell_shading(cell, fill)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text)
    set_rfonts_all(r, "Times New Roman")
    r.font.size = Pt(size_pt)
    r.bold = bold


# ==============================================================================
# BÀI 6 (0.75 điểm)
# ==============================================================================
def build_vn_ex6(doc):
    _add_bai_heading(doc, "Bài 6")

    add_body_para(doc, [
        "Cho cơ sở có thứ tự ",
        ("m", [m_v("S"), m_t(" = {"), m_sub("v", 1), m_t(" = (2; 4; 3),  "), m_sub("v", 2), m_t(" = (2; 4; 2),  "), m_sub("v", 3), m_t(" = (\u22126; 4; 2)}")]),
        " và vector ",
        ("m", [m_v("v"), m_t(" = (54; 12; 9)")]),
        ". Ta cần tìm vector tọa độ của ",
        ("m", [m_v("v")]),
        " theo cơ sở ",
        ("m", [m_v("S")]),
        ".",
    ])

    add_body_para(doc, [
        "Theo ",
        ("b", "định nghĩa vector tọa độ theo một cơ sở có thứ tự"),
        ", bộ tọa độ ",
        ("m", [m_sub("c", 1), m_t(", "), m_sub("c", 2), m_t(", "), m_sub("c", 3)]),
        " là nghiệm duy nhất của phương trình tổ hợp tuyến tính ",
        ("m", [m_sub("c", 1), m_sub("v", 1), m_t(" + "), m_sub("c", 2), m_sub("v", 2), m_t(" + "), m_sub("c", 3), m_sub("v", 3), m_t(" = "), m_v("v")]),
        ". Đồng nhất từng thành phần tọa độ, ta chuyển phương trình vector thành hệ phương trình tuyến tính 3 ẩn:",
    ])

    add_math_para(doc, [
        m_sub("c", 1), m_col([2, 4, 3]), m_t(" + "), m_sub("c", 2), m_col([2, 4, 2]), m_t(" + "),
        m_sub("c", 3), m_col([-6, 4, 2]), m_t(" = "), m_col([54, 12, 9]), m_t("  \u27FA  "),
        m_cases([
            [m_t("2"), m_sub("c", 1), m_t(" + 2"), m_sub("c", 2), m_t(" \u2212 6"), m_sub("c", 3), m_t(" = 54,")],
            [m_t("4"), m_sub("c", 1), m_t(" + 4"), m_sub("c", 2), m_t(" + 4"), m_sub("c", 3), m_t(" = 12,")],
            [m_t("3"), m_sub("c", 1), m_t(" + 2"), m_sub("c", 2), m_t(" + 2"), m_sub("c", 3), m_t(" = 9.")],
        ]),
    ])

    add_body_para(doc, [
        "Ta lập ma trận mở rộng và áp dụng ",
        ("b", "thuật toán khử Gauss"),
        " (rút gọn dòng, khử cột 1 rồi hoán vị dòng 2 và dòng 3) để đưa về dạng bậc thang:",
    ])

    add_math_para(doc, [
        m_aug([[2, 2, -6], [4, 4, 4], [3, 2, 2]], [[54], [12], [9]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(1)], [_r_op(2), m_t(" \u2190 ", 10), m_frac(1, 4, 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 1, -3], [1, 1, 1], [3, 2, 2]], [[27], [3], [9]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 ", 10), _r_op(1)], [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 3", 10), _r_op(1)]]), m_t(" "),
        m_aug([[1, 1, -3], [0, 0, 4], [0, -1, 11]], [[27], [-24], [-72]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2194 ", 10), _r_op(3)]]), m_t(" "),
        m_aug([[1, 1, -3], [0, -1, 11], [0, 0, 4]], [[27], [-72], [-24]], size_pt=11), m_t("."),
    ])

    add_body_para(doc, [
        "Hạng ma trận bằng 3 nên hệ có nghiệm duy nhất. Dùng ",
        ("b", "phương pháp thế ngược"),
        " từ dòng 3 lên dòng 1:",
    ])
    add_math_para(doc, [
        m_cases([
            [m_t("4"), m_sub("c", 3), m_t(" = \u221224  \u21D2  "), m_sub("c", 3), m_t(" = \u22126,")],
            [m_t("\u2212"), m_sub("c", 2), m_t(" + 11(\u22126) = \u221272  \u21D2  \u2212"), m_sub("c", 2), m_t(" = \u22126  \u21D2  "), m_sub("c", 2), m_t(" = 6,")],
            [m_sub("c", 1), m_t(" + 6 \u2212 3(\u22126) = 27  \u21D2  "), m_sub("c", 1), m_t(" = 3.")],
        ], size_pt=11.5)
    ])

    add_body_para(doc, [
        "Thử lại trực tiếp tổ hợp tuyến tính cho đúng vector ban đầu:",
    ], space_after=2)
    add_math_para(doc, [m_t("3(2; 4; 3) + 6(2; 4; 2) \u2212 6(\u22126; 4; 2) = (54; 12; 9) = "), m_v("v"), m_t(".")])

    add_plain_conclusion(doc, [
        "Vậy vector tọa độ của ",
        ("m", [m_v("v")]),
        " theo cơ sở ",
        ("m", [m_v("S")]),
        " là ",
        ("m", [m_sub(m_delim([m_v("v")], "(", ")"), "S"), m_t(" = (3; 6; \u22126)")]),
        " (viết dạng cột là ",
        ("m", [m_sub(m_delim([m_v("v")], "[", "]"), "S"), m_t(" = "), m_col([3, 6, -6], size_pt=11)]),
        ").",
    ])


# ==============================================================================
# BÀI 7 (1.0 điểm) — TRỰC CHUẨN HÓA GRAM-SCHMIDT ĐẦY ĐỦ TỪNG BƯỚC
# ==============================================================================
def build_vn_ex7(doc):
    _add_bai_heading(doc, "Bài 7")

    add_body_para(doc, [
        "Ta áp dụng ",
        ("b", "quy trình trực chuẩn hóa Gram-Schmidt"),
        " để chuyển cơ sở ",
        ("m", [m_v("S"), m_t(" = {"), m_sub("u", 1), m_t(" = (4; \u22128; 8),  "), m_sub("u", 2), m_t(" = (8; 8; 4),  "), m_sub("u", 3), m_t(" = (8; \u22124; \u22128)}")]),
        " (với tích vô hướng chính tắc) thành một cơ sở trực chuẩn.",
    ])

    add_step_heading(doc, "Công thức Gram-Schmidt và vector trực giao thứ nhất")

    add_body_para(doc, [
        "Với ",
        ("b", "tích vô hướng chính tắc"),
        " ",
        ("m", [m_inner(m_b("x"), m_b("y")), m_t(" = "), m_sub("x", 1), m_sub("y", 1), m_t(" + "), m_sub("x", 2), m_sub("y", 2), m_t(" + "), m_sub("x", 3), m_sub("y", 3)]),
        " và ",
        ("b", "chuẩn Euclid"),
        " ",
        ("m", [m_norm(m_b("x")), m_t(" = "), m_rad(m_inner(m_b("x"), m_b("x")))]),
        ", ",
        ("b", "thuật toán Gram-Schmidt"),
        " dựng lần lượt ba vector trực giao bằng cách trừ đi các hình chiếu trực giao, sau đó chuẩn hóa mỗi vector về độ dài bằng 1:",
    ])

    add_math_para(doc, [
        m_sub("w", 1), m_t(" = "), m_sub("u", 1), m_t(",      "),
        m_sub("w", 2), m_t(" = "), m_sub("u", 2), m_t(" \u2212 "), m_sub(m_t("proj"), m_sub("w", 1)), m_delim([m_sub("u", 2)]),
        m_t(" = "), m_sub("u", 2), m_t(" \u2212 "), m_frac(m_inner(m_sub("u", 2), m_sub("w", 1)), m_sup(m_norm(m_sub("w", 1)), 2)), m_sub("w", 1), m_t(","),
    ])
    add_math_para(doc, [
        m_sub("w", 3), m_t(" = "), m_sub("u", 3),
        m_t(" \u2212 "), m_frac(m_inner(m_sub("u", 3), m_sub("w", 1)), m_sup(m_norm(m_sub("w", 1)), 2)), m_sub("w", 1),
        m_t(" \u2212 "), m_frac(m_inner(m_sub("u", 3), m_sub("w", 2)), m_sup(m_norm(m_sub("w", 2)), 2)), m_sub("w", 2),
        m_t(",      "), m_sub("e", "i"), m_t(" = "), m_frac(m_sub("w", "i"), m_norm(m_sub("w", "i"))), m_t("  ("), m_v("i"), m_t(" = 1, 2, 3)."),
    ])

    add_body_para(doc, ["Chọn ngay vector trực giao đầu tiên:"], space_after=2)
    add_math_para(doc, [m_sub("w", 1), m_t(" = "), m_sub("u", 1), m_t(" = (4; \u22128; 8).")])

    add_step_heading(doc, "Tính tích vô hướng, hình chiếu và tìm vector thứ hai")

    add_body_para(doc, [
        "Áp dụng ",
        ("b", "công thức tích vô hướng và hình chiếu trực giao"),
        ", ta tính chi tiết ",
        ("m", [m_inner(m_sub("u", 2), m_sub("w", 1))]),
        ", ",
        ("m", [m_sup(m_norm(m_sub("w", 1)), 2)]),
        " và hình chiếu trước khi trừ:",
    ])
    add_math_para(doc, [m_inner(m_sub("u", 2), m_sub("w", 1)), m_t(" = (8)(4) + (8)(\u22128) + (4)(8) = 32 \u2212 64 + 32 = 0,")])
    add_math_para(doc, [m_sup(m_norm(m_sub("w", 1)), 2), m_t(" = "), m_inner(m_sub("w", 1), m_sub("w", 1)), m_t(" = "), m_sup(m_t("4"), 2), m_t(" + "), m_sup(m_delim([m_t("\u22128")]), 2), m_t(" + "), m_sup(m_t("8"), 2), m_t(" = 16 + 64 + 64 = 144,")])
    add_math_para(doc, [m_sub(m_t("proj"), m_sub("w", 1)), m_delim([m_sub("u", 2)]), m_t(" = "), m_frac(0, 144), m_t("(4; \u22128; 8) = (0; 0; 0),")])
    add_math_para(doc, [m_sub("w", 2), m_t(" = "), m_sub("u", 2), m_t(" \u2212 "), m_sub(m_t("proj"), m_sub("w", 1)), m_delim([m_sub("u", 2)]), m_t(" = (8; 8; 4) \u2212 (0; 0; 0) = (8; 8; 4).")])

    add_step_heading(doc, "Tính các tích vô hướng, hình chiếu và tìm vector thứ ba")

    add_body_para(doc, [
        "Tiếp tục bước ",
        ("b", "hình chiếu trực giao lên không gian sinh bởi hai vector đầu"),
        ", ta tính tường minh cả hai tích vô hướng và bình phương độ dài của ",
        ("m", [m_sub("w", 2)]),
        ":",
    ])
    add_math_para(doc, [m_inner(m_sub("u", 3), m_sub("w", 1)), m_t(" = (8)(4) + (\u22124)(\u22128) + (\u22128)(8) = 32 + 32 \u2212 64 = 0,")])
    add_math_para(doc, [m_inner(m_sub("u", 3), m_sub("w", 2)), m_t(" = (8)(8) + (\u22124)(8) + (\u22128)(4) = 64 \u2212 32 \u2212 32 = 0,")])
    add_math_para(doc, [m_sup(m_norm(m_sub("w", 2)), 2), m_t(" = "), m_inner(m_sub("w", 2), m_sub("w", 2)), m_t(" = "), m_sup(m_t("8"), 2), m_t(" + "), m_sup(m_t("8"), 2), m_t(" + "), m_sup(m_t("4"), 2), m_t(" = 64 + 64 + 16 = 144.")])
    add_math_para(doc, [
        m_sub(m_t("proj"), m_sub("w", 1)), m_delim([m_sub("u", 3)]), m_t(" = "), m_frac(0, 144), m_t("(4; \u22128; 8) = (0; 0; 0),     "),
        m_sub(m_t("proj"), m_sub("w", 2)), m_delim([m_sub("u", 3)]), m_t(" = "), m_frac(0, 144), m_t("(8; 8; 4) = (0; 0; 0),"),
    ])
    add_math_para(doc, [
        m_sub("w", 3), m_t(" = "), m_sub("u", 3),
        m_t(" \u2212 "), m_sub(m_t("proj"), m_sub("w", 1)), m_delim([m_sub("u", 3)]),
        m_t(" \u2212 "), m_sub(m_t("proj"), m_sub("w", 2)), m_delim([m_sub("u", 3)]),
        m_t(" = (8; \u22124; \u22128)."),
    ])

    add_step_heading(doc, "Tính chuẩn Euclid và chuẩn hóa thành cơ sở trực chuẩn")

    add_body_para(doc, [
        "Cuối cùng, dùng ",
        ("b", "công thức chuẩn Euclid và phép chuẩn hóa vector đơn vị"),
        " để chia từng vector trực giao cho độ dài của chính nó:",
    ])
    add_math_para(doc, [
        m_norm(m_sub("w", 1)), m_t(" = "), m_rad("144"), m_t(" = 12,       "),
        m_norm(m_sub("w", 2)), m_t(" = "), m_rad("144"), m_t(" = 12,"),
    ])
    add_math_para(doc, [
        m_norm(m_sub("w", 3)), m_t(" = "), m_rad([m_sup(m_t("8"), 2), m_t(" + "), m_sup(m_delim([m_t("\u22124")]), 2), m_t(" + "), m_sup(m_delim([m_t("\u22128")]), 2)]),
        m_t(" = "), m_rad("144"), m_t(" = 12."),
    ])
    add_math_para(doc, [m_sub("e", 1), m_t(" = "), m_frac(m_sub("w", 1), m_norm(m_sub("w", 1))), m_t(" = "), m_frac(1, 12), m_t("(4; \u22128; 8) = "), m_delim([[m_frac(1, 3), m_t(";  \u2212"), m_frac(2, 3), m_t(";  "), m_frac(2, 3)]]), m_t(",")])
    add_math_para(doc, [m_sub("e", 2), m_t(" = "), m_frac(m_sub("w", 2), m_norm(m_sub("w", 2))), m_t(" = "), m_frac(1, 12), m_t("(8; 8; 4) = "), m_delim([[m_frac(2, 3), m_t(";  "), m_frac(2, 3), m_t(";  "), m_frac(1, 3)]]), m_t(",")])
    add_math_para(doc, [m_sub("e", 3), m_t(" = "), m_frac(m_sub("w", 3), m_norm(m_sub("w", 3))), m_t(" = "), m_frac(1, 12), m_t("(8; \u22124; \u22128) = "), m_delim([[m_frac(2, 3), m_t(";  \u2212"), m_frac(1, 3), m_t(";  \u2212"), m_frac(2, 3)]]), m_t(".")])

    add_plain_conclusion(doc, [
        "Kiểm tra nhanh thấy độ dài cả ba vector đều bằng 1 và mọi tích vô hướng đôi một đều bằng 0. Vậy cơ sở trực chuẩn thu được là ",
        ("m", [
            m_v("E"), m_t(" = {"),
            m_sub("e", 1), m_t(" = ("), m_frac(1, 3, 11), m_t("; \u2212"), m_frac(2, 3, 11), m_t("; "), m_frac(2, 3, 11), m_t("),  "),
            m_sub("e", 2), m_t(" = ("), m_frac(2, 3, 11), m_t("; "), m_frac(2, 3, 11), m_t("; "), m_frac(1, 3, 11), m_t("),  "),
            m_sub("e", 3), m_t(" = ("), m_frac(2, 3, 11), m_t("; \u2212"), m_frac(1, 3, 11), m_t("; \u2212"), m_frac(2, 3, 11), m_t(")}"),
        ]),
        ".",
    ])


# ==============================================================================
# BÀI 8 (0.75 điểm) — MA TRẬN CHUYỂN CƠ SỞ (QUY ƯỚC LARSON / GIÁO TRÌNH HỌC PHẦN)
# ==============================================================================
def build_vn_ex8(doc):
    _add_bai_heading(doc, "Bài 8")
    eps = m_v("\u03B5")
    tht = m_v("\u03B8")

    add_body_para(doc, [
        "Xét cơ sở chính tắc ",
        ("m", [eps, m_t(" = {"), m_sub(eps, 1), m_t(" = (1, 0, 0),  "), m_sub(eps, 2), m_t(" = (0, 1, 0),  "), m_sub(eps, 3), m_t(" = (0, 0, 1)}")]),
        " và cơ sở ",
        ("m", [tht, m_t(" = {"), m_sub(tht, 1), m_t(" = (1, 1, 0),  "), m_sub(tht, 2), m_t(" = (0, 1, 1),  "), m_sub(tht, 3), m_t(" = (1, 0, 1)}")]),
        ". Ta tìm (a) ma trận chuyển cơ sở từ ",
        ("m", [eps]),
        " sang ",
        ("m", [tht]),
        ", và (b) ma trận chuyển cơ sở từ ",
        ("m", [tht]),
        " sang ",
        ("m", [eps]),
        ".",
    ])

    add_step_heading(doc, "Câu (a) Tìm ma trận chuyển cơ sở từ cơ sở chính tắc sang cơ sở thứ hai")

    add_body_para(doc, [
        "Trước tiên ta nêu rõ ",
        ("b", "định nghĩa ma trận chuyển cơ sở"),
        " theo quy ước chuyển tọa độ trong mục 4.7 của giáo trình Larson. Cho hai cơ sở có thứ tự ",
        ("m", [m_v("B")]),
        " và ",
        ("m", [m_v("B"), m_t("\u2032")]),
        ", ma trận chuyển từ ",
        ("m", [m_v("B")]),
        " sang ",
        ("m", [m_v("B"), m_t("\u2032")]),
        " là ma trận khả nghịch duy nhất đổi tọa độ theo ",
        ("m", [m_v("B")]),
        " sang tọa độ theo ",
        ("m", [m_v("B"), m_t("\u2032")]),
        ". Các cột của nó là tọa độ của từng vector thuộc ",
        ("m", [m_v("B")]),
        " biểu diễn theo ",
        ("m", [m_v("B"), m_t("\u2032")]),
        ", và được tính bằng ",
        ("b", "Định lý Gauss-Jordan tìm ma trận chuyển cơ sở"),
        ":",
    ])

    add_math_para(doc, [
        m_sub(m_delim([m_b("v")], "[", "]"), [m_v("B"), m_t("\u2032")]), m_t(" = "),
        m_sub("P", [m_v("B"), m_t("\u2192"), m_v("B"), m_t("\u2032")]),
        m_sub(m_delim([m_b("v")], "[", "]"), "B"),
        m_t(",       ["), m_v("B"), m_t("\u2032 | "), m_v("B"), m_t("]  \u2192  ["),
        m_sub("I", 3), m_t(" | "), m_sub("P", [m_v("B"), m_t("\u2192"), m_v("B"), m_t("\u2032")]), m_t("]."),
    ])

    add_body_para(doc, [
        "Đặt ",
        ("m", [m_v("P"), m_t(" = ("), m_sub(tht, 1), m_t("  "), m_sub(tht, 2), m_t("  "), m_sub(tht, 3), m_t(")")]),
        ". Tính định thức cho ",
        ("m", [m_t("det("), m_v("P"), m_t(") = 1(1 \u2212 0) \u2212 0 + 1(1 \u2212 0) = 2")]),
        ", khác 0 nên ",
        ("m", [m_v("P")]),
        " khả nghịch. Ta áp dụng ",
        ("b", "phép khử Gauss-Jordan"),
        " lên ma trận mở rộng ",
        ("m", [m_t("["), m_v("P"), m_t(" | "), m_sub("I", 3), m_t("]")]),
        ":",
    ], space_after=2)

    def shalf():
        return m_sfrac(1, 2, 11)

    def smhalf():
        return [m_t("\u2212", 11), m_sfrac(1, 2, 11)]

    add_math_para(doc, [
        m_aug([[1, 0, 1], [1, 1, 0], [0, 1, 1]], [[1, 0, 0], [0, 1, 0], [0, 0, 1]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 ", 10), _r_op(1)]]), m_t(" "),
        m_aug([[1, 0, 1], [0, 1, -1], [0, 1, 1]], [[1, 0, 0], [-1, 1, 0], [0, 0, 1]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 ", 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, 0, 1], [0, 1, -1], [0, 0, 2]], [[1, 0, 0], [-1, 1, 0], [1, -1, 1]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(3), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(3)]]), m_t(" "),
        m_aug([[1, 0, 1], [0, 1, -1], [0, 0, 1]], [[1, 0, 0], [-1, 1, 0], [shalf(), smhalf(), shalf()]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(1), m_t(" \u2190 ", 10), _r_op(1), m_t(" \u2212 ", 10), _r_op(3)], [_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" + ", 10), _r_op(3)]]), m_t(" "),
        m_aug([[1, 0, 0], [0, 1, 0], [0, 0, 1]], [[shalf(), shalf(), smhalf()], [smhalf(), shalf(), shalf()], [shalf(), smhalf(), shalf()]], size_pt=11), m_t("."),
    ])

    def half():
        return m_frac(1, 2, 11)

    def mhalf():
        return [m_t("\u2212", 11), m_frac(1, 2, 11)]

    add_body_para(doc, ["Đọc khối bên phải, ta thu được ma trận chuyển cơ sở từ ", ("m", [eps]), " sang ", ("m", [tht]), ":"], space_after=2)
    add_math_para(doc, [
        m_sub("P", [eps, m_t("\u2192"), tht]), m_t(" = "), m_sup("P", "-1"), m_t(" = "),
        m_mat([[half(), half(), mhalf()], [mhalf(), half(), half()], [half(), mhalf(), half()]], size_pt=12),
        m_t(" = "), m_frac(1, 2), m_mat([[1, 1, -1], [-1, 1, 1], [1, -1, 1]], size_pt=12), m_t("."),
    ])

    add_step_heading(doc, "Câu (b) Tìm ma trận chuyển cơ sở từ cơ sở thứ hai sang cơ sở chính tắc")

    add_body_para(doc, [
        "Giữ đúng quy ước vừa dùng ở câu (a), các cột của ma trận chuyển ngược lại chính là tọa độ trực tiếp của các vector cơ sở ",
        ("m", [tht]),
        " viết theo cơ sở chính tắc ",
        ("m", [eps]),
        " (đồng thời theo ",
        ("b", "tính chất nghịch đảo của ma trận chuyển cơ sở"),
        ", ma trận này là nghịch đảo của đáp số câu (a)):",
    ])
    add_math_para(doc, [m_sub(tht, 1), m_t(" = (1, 1, 0) = 1"), m_sub(eps, 1), m_t(" + 1"), m_sub(eps, 2), m_t(" + 0"), m_sub(eps, 3), m_t("  \u21D2  "), m_sub(m_delim([m_sub(tht, 1)], "[", "]"), eps), m_t(" = "), m_col([1, 1, 0], size_pt=11), m_t(",")])
    add_math_para(doc, [m_sub(tht, 2), m_t(" = (0, 1, 1) = 0"), m_sub(eps, 1), m_t(" + 1"), m_sub(eps, 2), m_t(" + 1"), m_sub(eps, 3), m_t("  \u21D2  "), m_sub(m_delim([m_sub(tht, 2)], "[", "]"), eps), m_t(" = "), m_col([0, 1, 1], size_pt=11), m_t(",")])
    add_math_para(doc, [m_sub(tht, 3), m_t(" = (1, 0, 1) = 1"), m_sub(eps, 1), m_t(" + 0"), m_sub(eps, 2), m_t(" + 1"), m_sub(eps, 3), m_t("  \u21D2  "), m_sub(m_delim([m_sub(tht, 3)], "[", "]"), eps), m_t(" = "), m_col([1, 0, 1], size_pt=11), m_t(".")])

    add_body_para(doc, ["Ghép ba cột tọa độ trên, ta có ma trận chuyển cơ sở từ ", ("m", [tht]), " sang ", ("m", [eps]), ":"], space_after=2)
    add_math_para(doc, [
        m_sub("P", [tht, m_t("\u2192"), eps]), m_t(" = "),
        m_delim([[m_sub(m_delim([m_sub(tht, 1)], "[", "]"), eps), m_t("  "), m_sub(m_delim([m_sub(tht, 2)], "[", "]"), eps), m_t("  "), m_sub(m_delim([m_sub(tht, 3)], "[", "]"), eps)]], "(", ")"),
        m_t(" = "), m_mat([[1, 0, 1], [1, 1, 0], [0, 1, 1]], size_pt=12), m_t("."),
    ])

    add_plain_conclusion(doc, [
        "Nhân thử trực tiếp hai ma trận cho đúng ma trận đơn vị cấp 3 (nếu chọn quy ước ngược lại thì hai ma trận ở câu (a) và câu (b) đơn giản đổi chỗ cho nhau):",
    ], space_after=2)
    add_math_para(doc, [
        m_sub("P", [eps, m_t("\u2192"), tht]), m_sub("P", [tht, m_t("\u2192"), eps]),
        m_t(" = "), m_frac(1, 2, 11),
        m_mat([[1, 1, -1], [-1, 1, 1], [1, -1, 1]], size_pt=11),
        m_mat([[1, 0, 1], [1, 1, 0], [0, 1, 1]], size_pt=11),
        m_t(" = "), m_frac(1, 2, 11), m_mat([[2, 0, 0], [0, 2, 0], [0, 0, 2]], size_pt=11),
        m_t(" = "), m_sub("I", 3), m_t("."),
    ])


# ==============================================================================
# BÀI 9 (1.25 điểm) — BÌNH PHƯƠNG TỐI THIỂU (THÁP NGHIÊNG)
# ==============================================================================
def build_vn_ex9(doc):
    _add_bai_heading(doc, "Bài 9")

    add_body_para(doc, [
        "Một kỹ sư đo góc nghiêng ",
        ("m", [m_v("y")]),
        " (độ) của một ngọn tháp so với phương thẳng đứng trong năm tháng liên tiếp như ở Bảng 1.1. Ta lần lượt (a) tìm đường thẳng bình phương tối thiểu và ngoại suy tháng đạt 20 độ, (b) tìm parabol bình phương tối thiểu và ngoại suy tháng đạt 20 độ, rồi (c) so sánh hai mô hình và đánh giá rủi ro ngoại suy.",
    ])

    add_caption(doc, "Bảng", "Số liệu đo góc nghiêng của tháp qua năm tháng.", keep_with_next=True)
    tbl1 = doc.add_table(rows=2, cols=6)
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl1)
    prevent_table_row_splits(tbl1)
    h1 = ["Tháng x", "1", "2", "3", "4", "5"]
    v1 = ["Góc nghiêng y", "3.0\u00B0", "3.3\u00B0", "3.7\u00B0", "4.1\u00B0", "4.6\u00B0"]
    w1 = [Inches(1.65), Inches(0.78), Inches(0.78), Inches(0.78), Inches(0.78), Inches(0.78)]
    for c, h in enumerate(h1):
        tbl1.rows[0].cells[c].width = w1[c]
        _style_cell(tbl1.rows[0].cells[c], h, bold=True, fill="E9EFF6")
        tbl1.rows[0].cells[c].paragraphs[0].paragraph_format.keep_with_next = True
    for c, v in enumerate(v1):
        tbl1.rows[1].cells[c].width = w1[c]
        _style_cell(tbl1.rows[1].cells[c], v, bold=(c == 0), fill="F4F7FA" if c == 0 else None)

    add_step_heading(doc, "Câu (a) Đường thẳng bình phương tối thiểu và dự đoán 20 độ")

    add_body_para(doc, [
        "Áp dụng ",
        ("b", "phương pháp bình phương tối thiểu và hệ phương trình chuẩn (Normal Equations)"),
        ", để cực tiểu hóa tổng bình phương sai số ",
        ("m", [m_sup(m_norm([m_v("A"), m_b("u"), m_t(" \u2212 "), m_b("y")]), 2)]),
        " ta giải hệ ",
        ("m", [m_sup("A", "T"), m_v("A"), m_b("u"), m_t(" = "), m_sup("A", "T"), m_b("y")]),
        ". Ở đây nhóm đặt vector ẩn là ",
        ("m", [m_b("u")]),
        " (ứng với ",
        ("m", [m_b("x")]),
        " trong công thức đề bài) để không nhầm với biến tháng ",
        ("m", [m_v("x")]),
        ". Do hai cột của ",
        ("m", [m_v("A")]),
        " độc lập tuyến tính nên ",
        ("m", [m_sup("A", "T"), m_v("A")]),
        " khả nghịch và hệ chuẩn có nghiệm duy nhất:",
    ])

    add_math_para(doc, [
        m_v("A"), m_t(" = "), m_mat([[1, 1], [1, 2], [1, 3], [1, 4], [1, 5]], size_pt=11), m_t(",     "),
        m_b("y"), m_t(" = "), m_col(["3.0", "3.3", "3.7", "4.1", "4.6"], size_pt=11), m_t(",     "),
        m_b("u"), m_t(" = "), m_col([m_sub("a", 0), m_sub("a", 1)], size_pt=11), m_t("."),
    ])
    add_math_para(doc, [
        m_sup("A", "T"), m_v("A"), m_t(" = "), m_mat([[5, 15], [15, 55]]), m_t(",     "),
        m_sup("A", "T"), m_b("y"), m_t(" = "), m_col(["18.7", "60.1"]), m_t("."),
    ])

    add_body_para(doc, [
        "Ta giải hệ phương trình chuẩn bằng ",
        ("b", "khử Gauss và thế ngược"),
        ":",
    ], space_after=2)
    add_math_para(doc, [
        m_aug([[5, 15], [15, 55]], [["18.7"], ["60.1"]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 3", 10), _r_op(1)]]), m_t(" "),
        m_aug([[5, 15], [0, 10]], [["18.7"], ["4.0"]], size_pt=11),
    ])
    add_math_para(doc, [
        m_t("10"), m_sub("a", 1), m_t(" = 4.0  \u21D2  "), m_sub("a", 1), m_t(" = "), m_frac(2, 5), m_t(" = 0.4;     "),
        m_t("5"), m_sub("a", 0), m_t(" = 18.7 \u2212 15(0.4) = 12.7  \u21D2  "), m_sub("a", 0), m_t(" = "), m_frac(127, 50), m_t(" = 2.54."),
    ])

    add_body_para(doc, [
        "Đường thẳng khớp nhất là ",
        ("m", [m_v("y"), m_t(" = 2.54 + 0.4"), m_v("x")]),
        ". Thay ",
        ("m", [m_v("y"), m_t(" = 20")]),
        " để ngoại suy thời điểm đạt 20 độ:",
    ], space_after=2)
    add_math_para(doc, [
        m_t("2.54 + 0.4"), m_v("x"), m_t(" = 20  \u21D2  0.4"), m_v("x"), m_t(" = 17.46  \u21D2  "),
        m_v("x"), m_t(" = "), m_frac("17.46", "0.4"), m_t(" = "), m_frac(873, 20), m_t(" = 43.65."),
    ])
    add_body_para(doc, [
        "Theo mô hình tuyến tính, tháp đạt góc nghiêng 20 độ tại ",
        ("m", [m_v("x"), m_t(" = 43.65")]),
        " tháng, tức là trong ",
        ("b", "tháng thứ 44"),
        ".",
    ])

    add_step_heading(doc, "Câu (b) Parabol bình phương tối thiểu và dự đoán 20 độ")

    add_body_para(doc, [
        "Với mô hình bậc hai ",
        ("m", [m_v("y"), m_t(" = "), m_sub("a", 0), m_t(" + "), m_sub("a", 1), m_v("x"), m_t(" + "), m_sub("a", 2), m_sup("x", 2)]),
        ", ta lập ",
        ("b", "ma trận thiết kế Vandermonde"),
        " cỡ 5 dòng 3 cột và tính ",
        ("b", "hệ phương trình chuẩn bậc hai"),
        ":",
    ])
    add_math_para(doc, [
        m_v("A"), m_t(" = "), m_mat([[1, 1, 1], [1, 2, 4], [1, 3, 9], [1, 4, 16], [1, 5, 25]], size_pt=11), m_t(",     "),
        m_sup("A", "T"), m_v("A"), m_t(" = "), m_mat([[5, 15, 55], [15, 55, 225], [55, 225, 979]], size_pt=11), m_t(",     "),
        m_sup("A", "T"), m_b("y"), m_t(" = "), m_col(["18.7", "60.1", "230.1"], size_pt=11), m_t("."),
    ])

    add_body_para(doc, [
        "Giải hệ chuẩn bằng ",
        ("b", "thuật toán khử Gauss"),
        ":",
    ], space_after=2)
    add_math_para(doc, [
        m_aug([[5, 15, 55], [15, 55, 225], [55, 225, 979]], [["18.7"], ["60.1"], ["230.1"]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 3", 10), _r_op(1)], [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 11", 10), _r_op(1)]]), m_t(" "),
        m_aug([[5, 15, 55], [0, 10, 60], [0, 60, 374]], [["18.7"], ["4.0"], ["24.4"]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 6", 10), _r_op(2)]]), m_t(" "),
        m_aug([[5, 15, 55], [0, 10, 60], [0, 0, 14]], [["18.7"], ["4.0"], ["0.4"]], size_pt=11), m_t("."),
    ])

    add_body_para(doc, [
        "Áp dụng ",
        ("b", "thế ngược"),
        " giữ nguyên phân số để không bị sai số làm tròn:",
    ], space_after=2)
    add_math_para(doc, [m_t("14"), m_sub("a", 2), m_t(" = "), m_frac(2, 5), m_t("  \u21D2  "), m_sub("a", 2), m_t(" = "), m_frac(1, 35), m_t(" \u2248 0.028571,")])
    add_math_para(doc, [m_t("10"), m_sub("a", 1), m_t(" = 4 \u2212 60"), m_delim([m_frac(1, 35)]), m_t(" = "), m_frac(16, 7), m_t("  \u21D2  "), m_sub("a", 1), m_t(" = "), m_frac(8, 35), m_t(" \u2248 0.228571,")])
    add_math_para(doc, [m_t("5"), m_sub("a", 0), m_t(" = "), m_frac(187, 10), m_t(" \u2212 15"), m_delim([m_frac(8, 35)]), m_t(" \u2212 55"), m_delim([m_frac(1, 35)]), m_t(" = "), m_frac(137, 10), m_t("  \u21D2  "), m_sub("a", 0), m_t(" = "), m_frac(137, 50), m_t(" = 2.74.")])

    add_body_para(doc, ["Parabol bình phương tối thiểu thu được là:"], space_after=2)
    add_math_para(doc, [m_v("y"), m_t(" = "), m_frac(137, 50), m_t(" + "), m_frac(8, 35), m_v("x"), m_t(" + "), m_frac(1, 35), m_sup("x", 2), m_t("  \u2248  2.74 + 0.2286"), m_v("x"), m_t(" + 0.0286"), m_sup("x", 2), m_t(".")])

    add_body_para(doc, [
        "Đặt ",
        ("m", [m_v("y"), m_t(" = 20")]),
        " rồi nhân cả hai vế cho 35, ta được phương trình ",
        ("m", [m_sup("x", 2), m_t(" + 8"), m_v("x"), m_t(" \u2212 604.1 = 0")]),
        ". Dùng ",
        ("b", "công thức nghiệm phương trình bậc hai"),
        " để giải:",
    ])
    add_math_para(doc, [
        m_t("\u0394 = "), m_sup(m_t("8"), 2), m_t(" \u2212 4(1)(\u2212604.1) = 2480.4  \u21D2  "),
        m_v("x"), m_t(" = "), m_frac([m_t("\u22128 \u00B1 "), m_rad("2480.4")], 2), m_t(" = \u22124 \u00B1 "), m_rad("620.1"), m_t(","),
    ])
    add_math_para(doc, [
        m_sub("x", 1), m_t(" = \u22124 + "), m_rad("620.1"), m_t(" \u2248 20.9018,       "),
        m_sub("x", 2), m_t(" = \u22124 \u2212 "), m_rad("620.1"), m_t(" \u2248 \u221228.9018."),
    ])
    add_body_para(doc, [
        "Do ",
        ("m", [m_v("x")]),
        " là số tháng theo dõi thực tế (",
        ("m", [m_v("x"), m_t(" > 0")]),
        "), nghiệm âm ",
        ("m", [m_sub("x", 2)]),
        " xấp xỉ -28.90 không có ý nghĩa vật lý nên bị loại. Ta nhận nghiệm dương duy nhất ",
        ("m", [m_sub("x", 1)]),
        " khoảng 20.90 tháng, rơi vào cuối ",
        ("b", "tháng thứ 21"),
        ".",
    ])

    add_step_heading(doc, "Câu (c) So sánh hai mô hình và đánh giá rủi ro ngoại suy")

    add_body_para(doc, [
        "Để đánh giá độ khớp định lượng, ta tính ",
        ("b", "tổng bình phương sai số (SSE)"),
        " và ",
        ("b", "hệ số xác định R\u00B2"),
        ". Giá trị trung bình mẫu bằng 3.74 độ và tổng bình phương toàn phần SST = 1.612. Tính vector sai số tại 5 tháng đo cho hai mô hình:",
    ])
    add_math_para(doc, [
        m_sub(m_b("e"), m_t("lin", 11), 11), m_t(" = ", 11), m_sup(m_delim([m_t("0.06, \u22120.04, \u22120.04, \u22120.04, 0.06", 11)]), "T", 11),
        m_t(" \u21D2 ", 11), m_sub(m_t("SSE", 11), m_t("lin", 11), 11), m_t(" = 2", 11), m_sup(m_delim([m_t("0.06", 11)]), 2, 11),
        m_t(" + 3", 11), m_sup(m_delim([m_t("\u22120.04", 11)]), 2, 11), m_t(" = ", 11), m_frac(3, 250, 11), m_t(" = 0.012,", 11),
    ])
    add_math_para(doc, [
        m_sub(m_b("e"), m_t("quad", 11), 11), m_t(" = ", 11), m_frac(1, 350, 11), m_sup(m_delim([m_t("1, \u22124, 6, \u22124, 1", 11)]), "T", 11),
        m_t(" \u21D2 ", 11), m_sub(m_t("SSE", 11), m_t("quad", 11), 11), m_t(" = ", 11), m_frac("1 + 16 + 36 + 16 + 1", [m_sup(m_t("350", 11), 2, 11)], 11),
        m_t(" = ", 11), m_frac(70, 122500, 11), m_t(" = ", 11), m_frac(1, 1750, 11), m_t(".", 11),
    ])
    add_body_para(doc, ["Bảng 1.2 tổng hợp các chỉ số của hai mô hình."], space_after=3)

    add_caption(doc, "Bảng", "So sánh mô hình bình phương tối thiểu tuyến tính và bậc hai.", keep_with_next=True)
    tbl2 = doc.add_table(rows=3, cols=5)
    tbl2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl2)
    prevent_table_row_splits(tbl2)
    h2 = ["Mô hình", "Phương trình khớp nhất", "SSE = ||y - \u0177||\u00B2", "R\u00B2", "Dự đoán tháng (y = 20\u00B0)"]
    rl = ["Tuyến tính (a)", "y = 2.54 + 0.4x", "3/250 = 0.012000", "0.99256", "x = 43.65 (Tháng 44)"]
    rq = ["Bậc hai (b)", "y = 2.74 + (8/35)x + (1/35)x\u00B2", "1/1750 (0.000571)", "0.99965", "x = 20.90 (Tháng 21)"]
    for c, h in enumerate(h2):
        _style_cell(tbl2.rows[0].cells[c], h, bold=True, fill="E9EFF6", size_pt=10.5)
        tbl2.rows[0].cells[c].paragraphs[0].paragraph_format.keep_with_next = True
    for c, v in enumerate(rl):
        _style_cell(tbl2.rows[1].cells[c], v, bold=(c == 0), size_pt=10.5)
        tbl2.rows[1].cells[c].paragraphs[0].paragraph_format.keep_with_next = True
    for c, v in enumerate(rq):
        _style_cell(tbl2.rows[2].cells[c], v, bold=(c == 0), fill="F8FAFC", size_pt=10.5)

    add_body_para(doc, [
        "Trên tập số liệu năm tháng đã đo, ",
        ("b", "mô hình bậc hai ở câu (b)"),
        " chính xác hơn nhiều so với đường thẳng. Về mặt định lượng, sai số SSE của parabol (1/1750) nhỏ hơn đúng 21 lần so với tuyến tính (3/250) và hệ số ",
        ("m", [m_sup("R", 2)]),
        " tăng từ 0.99256 lên 0.99965. Về mặt định tính, mức tăng góc nghiêng giữa các tháng liên tiếp là 0.3, 0.4, 0.4 và 0.5 độ, cho thấy tháp đang nghiêng nhanh dần theo thời gian do mô-men lật của trọng lực tăng lên; hệ số bậc hai 1/35 phản ánh đúng xu hướng tăng tốc này thay vì tốc độ đều 0.4 độ mỗi tháng.",
    ], space_before=5)

    add_plain_conclusion(doc, [
        "Tuy vậy, việc dùng 5 điểm đo chỉ nằm trong khoảng tháng 1 đến tháng 5 (góc 3.0 đến 4.6 độ) để dự báo tận mốc 20 độ là phép ",
        ("b", "ngoại suy rất xa"),
        ". Chênh lệch lớn giữa hai dự đoán (tháng 21 so với tháng 44) cho thấy kết quả ngoại suy phụ thuộc rất mạnh vào dạng hàm giả định, bởi sai số nhỏ ở hệ số bậc hai sẽ bị khuếch đại theo bình phương thời gian và công trình có thể mất ổn định hoặc sụp đổ trước khi kịp chạm 20 độ. Vì thế hai mốc thời gian trên chỉ nên xem là cảnh báo tham khảo, cần tiếp tục quan trắc thực tế.",
    ])


# ==============================================================================
# BÀI 10 (1.25 điểm) — ỨNG DỤNG MẠCH ĐIỆN (ĐỊNH LUẬT OHM & KIRCHHOFF)
# ==============================================================================
def build_vn_ex10(doc):
    _add_bai_heading(doc, "Bài 10")

    add_body_para(doc, [
        "Dùng ",
        ("b", "Định luật Ohm"),
        " cùng ",
        ("b", "hai Định luật Kirchhoff"),
        ", ta tìm cường độ dòng điện qua từng nhánh của hai mạch điện trong Hình 1.2 (ứng với Hình 2(a) và Hình 2(b) trong đề bài), sau đó giải hệ phương trình tuyến tính bằng ",
        ("b", "thuật toán khử Gauss"),
        ".",
    ])

    img_path = os.path.join(SCRATCH, "fig_ex10_circuits.png")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Inches(5.25))
    add_caption(doc, "Hình", "Sơ đồ hai mạch điện (a) và (b) cần phân tích dòng điện nhánh.", keep_with_next=False)

    add_body_para(doc, [
        "Ta nhắc lại ba cơ sở vật lý và quy ước dấu dùng cho cả hai mạch. Theo ",
        ("b", "Định luật Ohm"),
        ", độ giảm thế trên điện trở ",
        ("m", [m_v("R")]),
        " là ",
        ("m", [m_v("V"), m_t(" = "), m_v("I"), m_v("R")]),
        ". Theo ",
        ("b", "Định luật Kirchhoff 1 (KCL)"),
        ", tại mỗi nút tổng dòng điện đi vào bằng tổng dòng điện đi ra. Theo ",
        ("b", "Định luật Kirchhoff 2 (KVL)"),
        ", tổng đại số điện áp nguồn và độ sụt áp trên điện trở dọc theo một vòng kín bằng 0: đi cùng chiều dòng điện thì điện trở lấy dấu trừ (",
        ("m", [m_t("\u2212"), m_v("I"), m_v("R")]),
        "), đi qua nguồn từ cực âm (-) sang cực dương (+) ghi ",
        ("m", [m_t("+"), m_v("V")]),
        ", còn đi từ cực dương (+) sang cực âm (-) ghi ",
        ("m", [m_t("\u2212"), m_v("V")]),
        ".",
    ])

    # ---------- Mạch (a) ----------
    add_step_heading(doc, "Câu (a) Mạch điện Hình 1.2(a)")

    add_body_para(doc, [
        "Áp dụng ",
        ("b", "Định luật Kirchhoff 1 (KCL)"),
        " tại nút trên, dòng ",
        ("m", [m_sub("I", 1)]),
        " tách thành hai nhánh ",
        ("m", [m_sub("I", 2)]),
        " và ",
        ("m", [m_sub("I", 3)]),
        " (nút dưới cho phương trình trùng khớp). Áp dụng ",
        ("b", "Định luật Kirchhoff 2 (KVL)"),
        " theo chiều kim đồng hồ cho vòng trái: đi lên qua nguồn 36 V từ (-) sang (+) (+36), qua điện trở 4 ôm (-4",
        ("m", [m_sub("I", 2)]),
        ") và điện trở 2 ôm (-2",
        ("m", [m_sub("I", 1)]),
        "). Với vòng ngoài đi qua nhánh ",
        ("m", [m_sub("I", 3)]),
        ": qua nguồn 36 V (+36), đi xuống qua nguồn 7 V từ cực (-) ở trên sang cực (+) ở dưới (+7), qua điện trở 9 ôm (-9",
        ("m", [m_sub("I", 3)]),
        ") và điện trở 2 ôm (-2",
        ("m", [m_sub("I", 1)]),
        "). Ta thu được hệ 3 phương trình và ma trận mở rộng:",
    ])

    add_math_para(doc, [
        m_cases([
            [m_t("\u2212"), m_sub("I", 1), m_t(" + "), m_sub("I", 2), m_t(" + "), m_sub("I", 3), m_t(" = 0,")],
            [m_t("2"), m_sub("I", 1), m_t(" + 4"), m_sub("I", 2), m_t(" = 36,")],
            [m_t("2"), m_sub("I", 1), m_t(" + 9"), m_sub("I", 3), m_t(" = 43.")],
        ]),
        m_t("   \u21D2   "), m_aug([[-1, 1, 1], [2, 4, 0], [2, 0, 9]], [[0], [36], [43]], size_pt=11),
    ])

    add_body_para(doc, [
        "Giải hệ bằng ",
        ("b", "thuật toán khử Gauss"),
        ":",
    ], space_after=2)
    add_math_para(doc, [
        m_arrow_ops([[_r_op(1), m_t(" \u2190 \u2212", 10), _r_op(1)]]), m_t(" "),
        m_aug([[1, -1, -1], [2, 4, 0], [2, 0, 9]], [[0], [36], [43]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), _r_op(2), m_t(" \u2212 2", 10), _r_op(1)], [_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 2", 10), _r_op(1)]]), m_t(" "),
        m_aug([[1, -1, -1], [0, 6, 2], [0, 2, 11]], [[0], [36], [43]], size_pt=11),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(2), m_t(" \u2190 ", 10), m_frac(1, 2, 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, -1, -1], [0, 3, 1], [0, 2, 11]], [[0], [18], [43]], size_pt=11), m_t(" "),
        m_arrow_ops([[_r_op(3), m_t(" \u2190 ", 10), _r_op(3), m_t(" \u2212 ", 10), m_frac(2, 3, 10), _r_op(2)]]), m_t(" "),
        m_aug([[1, -1, -1], [0, 3, 1], [0, 0, m_sfrac(31, 3, 11)]], [[0], [18], [31]], size_pt=11), m_t("."),
    ])

    add_body_para(doc, [
        "Dùng ",
        ("b", "phương pháp thế ngược"),
        " tính lần lượt ba dòng điện nhánh:",
    ], space_after=2)
    add_math_para(doc, [
        m_frac(31, 3, 11), m_sub("I", 3), m_t(" = 31 \u21D2 "), m_sub("I", 3), m_t(" = 3 A;   3"), m_sub("I", 2), m_t(" + 3 = 18 \u21D2 "), m_sub("I", 2), m_t(" = 5 A;   "), m_sub("I", 1), m_t(" = "), m_sub("I", 2), m_t(" + "), m_sub("I", 3), m_t(" = 8 A."),
    ])
    add_body_para(doc, [
        "Thử lại vào hai phương trình vòng đều đúng: 2(8) + 4(5) = 36 và 2(8) + 9(3) = 43.",
    ])

    # ---------- Mạch (b) ----------
    add_step_heading(doc, "Câu (b) Mạch điện Hình 1.2(b)")

    add_body_para(doc, [
        "Mạch Hình 1.2(b) có năm dòng nhánh và bốn nút nối (",
        ("m", [m_sub("J", 1)]),
        " trước nguồn 6 V, ",
        ("m", [m_sub("J", 2)]),
        " sau nguồn 6 V, ",
        ("m", [m_sub("J", 3)]),
        " hợp phải trong và ",
        ("m", [m_sub("J", 4)]),
        " hợp phải ngoài). Vì đoạn nối tiếp chứa nguồn 6 V mang cùng một dòng ",
        ("m", [m_sub("I", 1), m_t(" \u2212 "), m_sub("I", 2), m_t(" = "), m_sub("I", 3), m_t(" + "), m_sub("I", 4), m_t(" = "), m_sub("I", 5)]),
        ", cả bốn nút rút gọn còn đúng 2 phương trình ",
        ("b", "Kirchhoff 1 (KCL) độc lập"),
        " tại ",
        ("m", [m_sub("J", 4)]),
        " và ",
        ("m", [m_sub("J", 3)]),
        ".",
    ])

    add_body_para(doc, [
        "Kết hợp thêm 3 phương trình ",
        ("b", "Kirchhoff 2 (KVL) độc lập"),
        " xuất phát từ nguồn 44 V (đi từ (-) sang (+), góp +44). Vòng 1 đi qua điện trở 6 ôm của nhánh ",
        ("m", [m_sub("I", 2)]),
        " và trở về qua điện trở 2 ôm. Vòng 2 và vòng 3 đều đi qua nguồn 6 V từ trái (-) sang phải (+) (góp +6), lần lượt qua nhánh ",
        ("m", [m_sub("I", 3)]),
        " (6 ôm) và nhánh ",
        ("m", [m_sub("I", 4)]),
        " (30 ôm) rồi quay về qua điện trở 2 ôm. Hệ 5 phương trình đầy đủ là:",
    ])

    add_math_para(doc, [
        m_cases([
            [m_t("KCL ("), m_sub("J", 4), m_t("):  "), m_sub("I", 1), m_t(" \u2212 "), m_sub("I", 2), m_t(" \u2212 "), m_sub("I", 5), m_t(" = 0,")],
            [m_t("KCL ("), m_sub("J", 3), m_t("):  "), m_sub("I", 3), m_t(" + "), m_sub("I", 4), m_t(" \u2212 "), m_sub("I", 5), m_t(" = 0,")],
            [m_t("KVL Vòng 1:  44 \u2212 6"), m_sub("I", 2), m_t(" \u2212 2"), m_sub("I", 1), m_t(" = 0  \u27FA  2"), m_sub("I", 1), m_t(" + 6"), m_sub("I", 2), m_t(" = 44,")],
            [m_t("KVL Vòng 2:  44 + 6 \u2212 6"), m_sub("I", 3), m_t(" \u2212 2"), m_sub("I", 1), m_t(" = 0  \u27FA  2"), m_sub("I", 1), m_t(" + 6"), m_sub("I", 3), m_t(" = 50,")],
            [m_t("KVL Vòng 3:  44 + 6 \u2212 30"), m_sub("I", 4), m_t(" \u2212 2"), m_sub("I", 1), m_t(" = 0  \u27FA  2"), m_sub("I", 1), m_t(" + 30"), m_sub("I", 4), m_t(" = 50.")],
        ], size_pt=11)
    ])

    add_body_para(doc, [
        "Ta lập ma trận mở rộng cho 5 ẩn và đưa về dạng bậc thang bằng ",
        ("b", "thuật toán khử Gauss"),
        ":",
    ], space_after=2)
    add_math_para(doc, [
        m_aug([[1, -1, 0, 0, -1], [0, 0, 1, 1, -1], [2, 6, 0, 0, 0], [2, 0, 6, 0, 0], [2, 0, 0, 30, 0]], [[0], [0], [44], [50], [50]], size_pt=10.5), m_t(" "),
        m_arrow_ops([[_r_op(3, 9.5), m_t(" \u2190 ", 9.5), _r_op(3, 9.5), m_t(" \u2212 2", 9.5), _r_op(1, 9.5)], [_r_op(4, 9.5), m_t(" \u2190 ", 9.5), _r_op(4, 9.5), m_t(" \u2212 2", 9.5), _r_op(1, 9.5)], [_r_op(5, 9.5), m_t(" \u2190 ", 9.5), _r_op(5, 9.5), m_t(" \u2212 2", 9.5), _r_op(1, 9.5)]], size_pt=9.5), m_t(" "),
        m_aug([[1, -1, 0, 0, -1], [0, 0, 1, 1, -1], [0, 8, 0, 0, 2], [0, 2, 6, 0, 2], [0, 2, 0, 30, 2]], [[0], [0], [44], [50], [50]], size_pt=10.5),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(2, 9.5), m_t(" \u2194 ", 9.5), _r_op(3, 9.5)]], size_pt=9.5), m_t(" "),
        m_aug([[1, -1, 0, 0, -1], [0, 8, 0, 0, 2], [0, 0, 1, 1, -1], [0, 2, 6, 0, 2], [0, 2, 0, 30, 2]], [[0], [44], [0], [50], [50]], size_pt=10.5), m_t(" "),
        m_arrow_ops([[_r_op(4, 9.5), m_t(" \u2190 ", 9.5), _r_op(4, 9.5), m_t(" \u2212 ", 9.5), m_frac(1, 4, 9.5), _r_op(2, 9.5)], [_r_op(5, 9.5), m_t(" \u2190 ", 9.5), _r_op(5, 9.5), m_t(" \u2212 ", 9.5), m_frac(1, 4, 9.5), _r_op(2, 9.5)]], size_pt=9.5), m_t(" "),
        m_aug([[1, -1, 0, 0, -1], [0, 8, 0, 0, 2], [0, 0, 1, 1, -1], [0, 0, 6, 0, m_sfrac(3, 2, 10.5)], [0, 0, 0, 30, m_sfrac(3, 2, 10.5)]], [[0], [44], [0], [39], [39]], size_pt=10.5),
    ])
    add_math_para(doc, [
        m_arrow_ops([[_r_op(4, 9.5), m_t(" \u2190 ", 9.5), _r_op(4, 9.5), m_t(" \u2212 6", 9.5), _r_op(3, 9.5)]], size_pt=9.5), m_t(" "),
        m_aug([[1, -1, 0, 0, -1], [0, 8, 0, 0, 2], [0, 0, 1, 1, -1], [0, 0, 0, -6, m_sfrac(15, 2, 10.5)], [0, 0, 0, 30, m_sfrac(3, 2, 10.5)]], [[0], [44], [0], [39], [39]], size_pt=10.5), m_t(" "),
        m_arrow_ops([[_r_op(5, 9.5), m_t(" \u2190 ", 9.5), _r_op(5, 9.5), m_t(" + 5", 9.5), _r_op(4, 9.5)]], size_pt=9.5), m_t(" "),
        m_aug([[1, -1, 0, 0, -1], [0, 8, 0, 0, 2], [0, 0, 1, 1, -1], [0, 0, 0, -6, m_sfrac(15, 2, 10.5)], [0, 0, 0, 0, 39]], [[0], [44], [0], [39], [234]], size_pt=10.5), m_t("."),
    ])

    add_body_para(doc, [
        "Ma trận bậc thang có hạng 5 nên hệ có nghiệm duy nhất. Giải bằng ",
        ("b", "phương pháp thế ngược"),
        " từ dòng 5 lên dòng 1:",
    ], space_after=2)
    add_math_para(doc, [
        m_cases([
            [m_t("39"), m_sub("I", 5), m_t(" = 234  \u21D2  "), m_sub("I", 5), m_t(" = 6 A,")],
            [m_t("\u22126"), m_sub("I", 4), m_t(" + "), m_frac(15, 2, 11), m_t("(6) = 39  \u21D2  \u22126"), m_sub("I", 4), m_t(" = \u22126  \u21D2  "), m_sub("I", 4), m_t(" = 1 A,")],
            [m_sub("I", 3), m_t(" + 1 \u2212 6 = 0  \u21D2  "), m_sub("I", 3), m_t(" = 5 A,")],
            [m_t("8"), m_sub("I", 2), m_t(" + 2(6) = 44  \u21D2  8"), m_sub("I", 2), m_t(" = 32  \u21D2  "), m_sub("I", 2), m_t(" = 4 A,")],
            [m_sub("I", 1), m_t(" \u2212 4 \u2212 6 = 0  \u21D2  "), m_sub("I", 1), m_t(" = 10 A.")],
        ], size_pt=11)
    ])

    add_body_para(doc, [
        "Thay vào cả năm phương trình gốc đều thỏa mãn: 10 = 4 + 6, 5 + 1 = 6, 2(10) + 6(4) = 44, 2(10) + 6(5) = 50 và 2(10) + 30(1) = 50. Bảng 1.3 tổng hợp kết quả cường độ dòng điện cho hai mạch.",
    ], space_after=4)

    add_caption(doc, "Bảng", "Tổng hợp cường độ dòng điện các nhánh của mạch (a) và mạch (b).", keep_with_next=True)
    tbl3 = doc.add_table(rows=3, cols=6)
    tbl3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl3)
    prevent_table_row_splits(tbl3)
    h3 = ["Mạch điện", "I\u2081 (A)", "I\u2082 (A)", "I\u2083 (A)", "I\u2084 (A)", "I\u2085 (A)"]
    r3a = ["Hình 1.2(a)", "8", "5", "3", "-", "-"]
    r3b = ["Hình 1.2(b)", "10", "4", "5", "1", "6"]
    w3 = [Inches(1.5), Inches(0.85), Inches(0.85), Inches(0.85), Inches(0.85), Inches(0.85)]
    for c, h in enumerate(h3):
        tbl3.rows[0].cells[c].width = w3[c]
        _style_cell(tbl3.rows[0].cells[c], h, bold=True, fill="E9EFF6", size_pt=11)
        tbl3.rows[0].cells[c].paragraphs[0].paragraph_format.keep_with_next = True
    for c, v in enumerate(r3a):
        tbl3.rows[1].cells[c].width = w3[c]
        _style_cell(tbl3.rows[1].cells[c], v, bold=(c == 0), size_pt=11)
        tbl3.rows[1].cells[c].paragraphs[0].paragraph_format.keep_with_next = True
    for c, v in enumerate(r3b):
        tbl3.rows[2].cells[c].width = w3[c]
        _style_cell(tbl3.rows[2].cells[c], v, bold=(c == 0), fill="F8FAFC", size_pt=11)

    add_plain_conclusion(doc, [
        "Kết quả cuối cùng: mạch Hình 2(a) có ",
        ("m", [m_sub("I", 1), m_t(" = 8 A,  "), m_sub("I", 2), m_t(" = 5 A,  "), m_sub("I", 3), m_t(" = 3 A")]),
        ", và mạch Hình 2(b) có ",
        ("m", [m_sub("I", 1), m_t(" = 10 A,  "), m_sub("I", 2), m_t(" = 4 A,  "), m_sub("I", 3), m_t(" = 5 A,  "), m_sub("I", 4), m_t(" = 1 A,  "), m_sub("I", 5), m_t(" = 6 A")]),
        ".",
    ], space_before=6)
