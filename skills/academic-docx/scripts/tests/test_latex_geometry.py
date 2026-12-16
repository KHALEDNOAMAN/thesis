"""
Bộ kiểm thử đơn vị toàn diện cho `latex_omml.py` và `geometry_plots.py`.

Bao phủ:
- Biên dịch LaTeX sang OMML ECMA-376 (phân số, căn bậc n, nary, giới hạn, ma trận,
  ma trận mở rộng, cases, ngoặc co giãn, dấu mũ/vector, toán tử ISO 80000-2, Hy Lạp,
  fallback an toàn khi macro lạ/cú pháp thiếu).
- Kiểm định cây XML OMML (`validate_omml_tree`) cả trường hợp hợp lệ lẫn cố ý sai cấu trúc.
- Tách văn xuôi trộn công thức nội tuyến (`parse_inline_latex_segments`) bảo toàn `\\$100`.
- Lưu thực tế vào `.docx` kèm bảng không viền 3 cột đánh số phương trình `(1.1)` đủ 4 nhóm font.
- Độ chính xác đại số vector hình học 2D (< 1e-9) và đẩy nhãn đỉnh.
- Dựng và kết xuất ảnh PNG thật (> 10 KB, hợp lệ qua PIL) cho cả 2D Euclid, đồ thị giải tích,
  hình chóp 3D và lăng trụ 3D có tự phát hiện cạnh khuất nét đứt.
- Cơ chế `render_tikz_or_fallback` tự chuyển mượt sang Matplotlib STIX khi thiếu TeX.
"""
from __future__ import annotations

import math
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import numpy as np
from docx import Document
from lxml import etree
from PIL import Image

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import geometry_plots as gp  # noqa: E402
import latex_omml as lo  # noqa: E402
from omml_builder import M, W, _m, add_body_para  # noqa: E402


def _extract_omml_text(el: etree._Element) -> str:
    return "".join(t.text or "" for t in el.findall(f".//{M}t"))


class TestLatexToOmml(unittest.TestCase):
    """Kiểm thử trình biên dịch LaTeX -> OMML và bộ kiểm định cấu trúc XML."""

    def _compile_and_validate(self, latex: str, display: bool = True) -> etree._Element:
        el = lo.latex_to_omml(latex, display=display)
        ok, errs = lo.validate_omml_tree(el)
        self.assertTrue(ok, f"OMML không hợp lệ cho {latex!r}: {errs}")
        return el

    def test_display_and_inline_root_tags(self) -> None:
        inline_el = lo.latex_to_omml(r"x^2 + y^2 = r^2", display=False)
        display_el = lo.latex_to_omml(r"x^2 + y^2 = r^2", display=True)
        self.assertEqual(inline_el.tag, f"{M}oMath")
        self.assertEqual(display_el.tag, f"{M}oMathPara")
        self.assertTrue(lo.validate_omml_tree(inline_el)[0])
        self.assertTrue(lo.validate_omml_tree(display_el)[0])

    def test_fractions_and_radicals(self) -> None:
        el_frac = self._compile_and_validate(r"\frac{-b \pm \sqrt{b^2 - 4ac}}{2a}")
        self.assertIsNotNone(el_frac.find(f".//{M}f"))
        self.assertIsNotNone(el_frac.find(f".//{M}rad"))

        el_sfrac = self._compile_and_validate(r"\sfrac{3}{4} + \dfrac{1}{2} + \tfrac{5}{6}")
        skw_types = [t.get(f"{M}val") for t in el_sfrac.findall(f".//{M}fPr/{M}type")]
        self.assertIn("skw", skw_types)

        el_cbrt = self._compile_and_validate(r"\sqrt[3]{x^2 + 1}")
        rad = el_cbrt.find(f".//{M}rad")
        self.assertIsNotNone(rad)
        deg_hide = rad.find(f"{M}radPr/{M}degHide")
        self.assertIsNotNone(deg_hide)
        self.assertEqual(deg_hide.get(f"{M}val"), "0")
        deg = rad.find(f"{M}deg")
        self.assertEqual(_extract_omml_text(deg), "3")

    def test_scripts_nested_and_nary_and_limits(self) -> None:
        el_scripts = self._compile_and_validate(r"x_{i,j}^{(k)} + A^T + P^{-1} + e^{x^2} + 90^\circ")
        self.assertIsNotNone(el_scripts.find(f".//{M}sSubSup"))
        self.assertTrue(len(el_scripts.findall(f".//{M}sSup")) >= 3)

        el_sum = self._compile_and_validate(r"\sum_{i=1}^{n} x_i + \prod_{k=1}^{m} a_k")
        narys = el_sum.findall(f".//{M}nary")
        self.assertEqual(len(narys), 2)
        chrs = [n.find(f"{M}naryPr/{M}chr").get(f"{M}val") for n in narys]
        self.assertEqual(chrs, ["\u2211", "\u220F"])

        el_int = self._compile_and_validate(r"\int_0^\infty e^{-x^2}\,dx + \iint_D f\,dA + \oint_C \vec{F}\cdot d\vec{r}")
        self.assertEqual(len(el_int.findall(f".//{M}nary")), 3)

        el_setops = self._compile_and_validate(r"\bigcup_{i=1}^k A_i \cap \bigcap_{j=1}^m B_j")
        self.assertEqual(len(el_setops.findall(f".//{M}nary")), 2)

        el_lim = self._compile_and_validate(r"\lim_{x \to 0} \frac{\sin x}{x} = 1")
        lim_low = el_lim.find(f".//{M}limLow")
        self.assertIsNotNone(lim_low)
        self.assertEqual(_extract_omml_text(lim_low.find(f"{M}e")), "lim")
        self.assertIn("\u2192", _extract_omml_text(lim_low.find(f"{M}lim")))

    def test_matrices_augmented_cases_and_delimiters(self) -> None:
        el_pmat = self._compile_and_validate(r"\begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}")
        d_pmat = el_pmat.find(f".//{M}d")
        self.assertEqual(d_pmat.find(f"{M}dPr/{M}begChr").get(f"{M}val"), "(")
        self.assertEqual(d_pmat.find(f"{M}dPr/{M}endChr").get(f"{M}val"), ")")
        self.assertEqual(len(d_pmat.findall(f"{M}e")), 1)

        for env, beg, end in (("bmatrix", "[", "]"), ("vmatrix", "|", "|"), ("Bmatrix", "{", "}")):
            el = self._compile_and_validate(rf"\begin{{{env}}} a & b \\ c & d \end{{{env}}}")
            d = el.find(f".//{M}d")
            self.assertEqual(d.find(f"{M}dPr/{M}begChr").get(f"{M}val"), beg)
            self.assertEqual(d.find(f"{M}dPr/{M}endChr").get(f"{M}val"), end)

        # Ma trận mở rộng array{cc|c} biên dịch thành m_aug (sepChr="|")
        el_aug = self._compile_and_validate(r"\begin{array}{cc|c} 1 & 2 & 5 \\ 3 & 4 & 11 \end{array}")
        d_aug = el_aug.find(f".//{M}d")
        self.assertEqual(d_aug.find(f"{M}dPr/{M}sepChr").get(f"{M}val"), "|")
        self.assertEqual(len(d_aug.findall(f"{M}e")), 2)

        # Khi bọc trong \left[ ... \right], không sinh 2 cặp <m:d> lồng nhau
        el_aug_wrapped = self._compile_and_validate(
            r"\left[\begin{array}{cc|c} 1 & 2 & 5 \\ 3 & 4 & 11 \end{array}\right]"
        )
        self.assertEqual(len(el_aug_wrapped.findall(f".//{M}d")), 1)
        self.assertEqual(el_aug_wrapped.find(f".//{M}d/{M}dPr/{M}begChr").get(f"{M}val"), "[")
        self.assertEqual(el_aug_wrapped.find(f".//{M}d/{M}dPr/{M}sepChr").get(f"{M}val"), "|")

        # Hệ phương trình cases qua m_cases
        el_cases = self._compile_and_validate(
            r"f(x) = \begin{cases} x^2 & \text{khi } x \ge 0 \\ -x & \text{khi } x < 0 \end{cases}"
        )
        d_cases = el_cases.find(f".//{M}d")
        self.assertEqual(d_cases.find(f"{M}dPr/{M}begChr").get(f"{M}val"), "{")
        self.assertEqual(d_cases.find(f"{M}dPr/{M}endChr").get(f"{M}val"), "")

        # Ngoặc co giãn đơn không được tạo >=2 thẻ <m:e>
        el_delim = self._compile_and_validate(
            r"\left( a + b + c \right) + \left\| \vec{v} \right\| + \left\langle u, v \right\rangle + \left. \frac{dy}{dx} \right|_{x=0}"
        )
        for d in el_delim.findall(f".//{M}d"):
            self.assertEqual(len(d.findall(f"{M}e")), 1, "Nội dung đơn trong ngoặc phải có duy nhất 1 thẻ <m:e>")

    def test_accents_iso_operators_greek_and_blackboard(self) -> None:
        el = self._compile_and_validate(
            r"\hat{\beta}_1 + \widehat{y} + \bar{x} + \overline{AB} + \vec{v} + \overrightarrow{CD} + \tilde{z} + \dot{x} + \ddot{x}"
        )
        self.assertGreaterEqual(len(el.findall(f".//{M}acc")), 7)
        self.assertEqual(len(el.findall(f".//{M}bar")), 1)

        el_r3 = self._compile_and_validate(
            r"\mathbf{x} \in \mathbb{R}^3, \det(\mathbf{A}) \neq 0 \implies \rank(\mathbf{A}) = 3"
        )
        txt = _extract_omml_text(el_r3)
        self.assertIn("\u211D", txt)  # ℝ
        self.assertIn("det", txt)
        self.assertIn("rank", txt)
        self.assertIn("\u2260", txt)  # ≠
        self.assertIn("\u21D2", txt)  # ⇒

        # Kiểm tra toán tử ISO 80000-2 có thẻ <m:nor/>
        for r in el_r3.findall(f".//{M}r"):
            rt = "".join(t.text or "" for t in r.findall(f"{M}t"))
            if rt in ("det", "rank"):
                self.assertIsNotNone(r.find(f"{M}rPr/{M}nor"), f"Toán tử {rt} phải có <m:nor/>")

        el_greek = self._compile_and_validate(
            r"\alpha + \varepsilon + \varphi + \Gamma + \Omega, \forall x \in \mathbb{N}, \angle ABC = 90^\circ, AB \perp CD, \triangle ABC"
        )
        gtxt = _extract_omml_text(el_greek)
        for ch in ("\u03B1", "\u03B5", "\u03C6", "\u0393", "\u03A9", "\u2200", "\u2115", "\u2220", "\u22A5", "\u25B3"):
            self.assertIn(ch, gtxt)

    def test_advanced_latex_edge_cases(self) -> None:
        # Phân số không ngoặc nhọn \frac12 và mũ trước chỉ số x^{(k)}_{i,j}
        el_unbraced = self._compile_and_validate(r"\frac12 + x^{(k)}_{i,j} + f''(x) + g'_i(x)")
        f_el = el_unbraced.find(f".//{M}f")
        self.assertEqual(_extract_omml_text(f_el.find(f"{M}num")), "1")
        self.assertEqual(_extract_omml_text(f_el.find(f"{M}den")), "2")
        ssubsup = el_unbraced.find(f".//{M}sSubSup")
        self.assertIsNotNone(ssubsup)
        self.assertEqual(_extract_omml_text(ssubsup.find(f"{M}sub")), "i,j")
        self.assertEqual(_extract_omml_text(ssubsup.find(f"{M}sup")), "(k)")

        # \middle| trong tập hợp co giãn & ma trận trần & chuỗi rỗng
        el_mid = self._compile_and_validate(r"\left\{ x \in \mathbb{R} \middle| x > 0 \right\}")
        d_mid = el_mid.find(f".//{M}d")
        self.assertEqual(d_mid.find(f"{M}dPr/{M}sepChr").get(f"{M}val"), "|")
        self.assertEqual(len(d_mid.findall(f"{M}e")), 2)

        el_bare = self._compile_and_validate(r"\begin{matrix} a & b \\ c & d \end{matrix}")
        self.assertIsNotNone(el_bare.find(f".//{M}m"))
        self.assertIsNone(el_bare.find(f".//{M}d"))

        self._compile_and_validate("")
        self._compile_and_validate("   ")
        self._compile_and_validate(r"\frac{1}{\sqrt[3]{1 + \left(\frac{\alpha}{\beta}\right)^2}}")

        # Dấu $ lẻ không có cặp đóng trong văn xuôi không gây lỗi
        segs_unmatched = lo.parse_inline_latex_segments(r"Mức giá 50$ và \$100 không có công thức.")
        self.assertEqual("".join(segs_unmatched), "Mức giá 50$ và $100 không có công thức.")

    def test_safe_fallback_and_validator_catches_broken_trees(self) -> None:
        # Macro lạ và lỗi cú pháp nhẹ không gây crash, kết quả vẫn qua validate_omml_tree
        with self.assertLogs("latex_omml", level="WARNING"):
            el_bad = self._compile_and_validate(r"\nonexistentmacro{x} + ^2 + \left( a + b")
        self.assertIn("nonexistentmacro", _extract_omml_text(el_bad))

        # Cố ý tạo <m:sSup> có <m:e/> rỗng -> validate_omml_tree phải báo False
        broken_sup = _m("oMath")
        sSup = _m("sSup")
        sSup.append(_m("sSupPr"))
        sSup.append(_m("e"))  # rỗng!
        sup = _m("sup")
        sup.append(lo.m_t("2"))
        sSup.append(sup)
        broken_sup.append(sSup)
        ok, errs = lo.validate_omml_tree(broken_sup)
        self.assertFalse(ok)
        self.assertTrue(any("sSup" in e and "<m:e>" in e for e in errs))

        # Cố ý tạo <m:rad> thiếu <m:deg> -> báo False
        broken_rad = _m("oMath")
        rad = _m("rad")
        rad.append(_m("radPr"))
        e = _m("e")
        e.append(lo.m_v("x"))
        rad.append(e)
        broken_rad.append(rad)
        ok2, errs2 = lo.validate_omml_tree(broken_rad)
        self.assertFalse(ok2)
        self.assertTrue(any("deg" in err for err in errs2))

        # Cố ý tạo <m:f> thiếu <m:den> -> báo False
        broken_f = _m("oMath")
        f = _m("f")
        num = _m("num")
        num.append(lo.m_t("1"))
        f.append(num)
        f.append(_m("den"))  # rỗng!
        broken_f.append(f)
        ok3, errs3 = lo.validate_omml_tree(broken_f)
        self.assertFalse(ok3)
        self.assertTrue(any("den" in err for err in errs3))

    def test_parse_inline_latex_segments_and_docx_roundtrip(self) -> None:
        prose = r"Chi phí dự toán là \$100 cho đường tròn $x^2 + y^2 = r^2$ trong không gian $\mathbb{R}^2$."
        segs = lo.parse_inline_latex_segments(prose, size_pt=12)
        self.assertEqual(segs[0], "Chi phí dự toán là $100 cho đường tròn ")
        self.assertIsInstance(segs[1], tuple)
        self.assertEqual(segs[1][0], "m")
        self.assertEqual(segs[2], " trong không gian ")
        self.assertIsInstance(segs[3], tuple)
        self.assertEqual(segs[3][0], "m")
        self.assertEqual(segs[4], ".")

        # Kiểm tra lưu thực tế vào tệp .docx tạm bằng add_body_para và add_latex_math_para(..., equation_number="(1.1)")
        with tempfile.TemporaryDirectory() as tmpdir:
            out_docx = Path(tmpdir) / "math_sample.docx"
            doc = Document()
            add_body_para(doc, segs)
            lo.add_latex_math_para(
                doc,
                r"\hat{\beta}_1 = \frac{\sum_{i=1}^{n}(x_i - \bar{x})(y_i - \bar{y})}{\sum_{i=1}^{n}(x_i - \bar{x})^2}",
                equation_number="(1.1)",
            )
            lo.add_latex_math_para(doc, r"\lim_{x \to 0} \frac{\sin x}{x} = 1")
            doc.save(str(out_docx))

            self.assertTrue(out_docx.is_file())
            with zipfile.ZipFile(out_docx, "r") as zf:
                doc_root = etree.fromstring(zf.read("word/document.xml"))

            # Toàn bộ phần tử OMML trong document.xml phải hợp lệ
            omaths = doc_root.findall(f".//{M}oMath")
            self.assertEqual(len(omaths), 4)
            for om in omaths:
                ok, errs = lo.validate_omml_tree(om)
                self.assertTrue(ok, f"OMML trong docx lỗi: {errs}")

            # Bảng công thức có số (1.1), không viền và đủ thuộc tính w:eastAsia
            tables = doc_root.findall(f".//{W}tbl")
            self.assertEqual(len(tables), 1)
            tbl = tables[0]
            tbl_text = "".join(t.text or "" for t in tbl.findall(f".//{W}t"))
            self.assertIn("(1.1)", tbl_text)
            for r in tbl.findall(f".//{W}r"):
                r_txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
                if r_txt.strip():
                    rFonts = r.find(f"{W}rPr/{W}rFonts")
                    self.assertIsNotNone(rFonts)
                    self.assertEqual(rFonts.get(f"{W}eastAsia"), "Times New Roman")
            bdr_vals = {b.get(f"{W}val") for b in tbl.findall(f"{W}tblPr/{W}tblBorders/*")}
            self.assertEqual(bdr_vals, {"none"})


class TestGeometryEngine(unittest.TestCase):
    """Kiểm thử độ chính xác hình học 2D, phát hiện cạnh khuất 3D, xuất PNG và TikZ fallback."""

    def test_2d_exact_vector_constructions(self) -> None:
        sc = gp.GeometryScene2D()
        A = np.array(sc.add_point("A", 1.2, 3.8))
        B = np.array(sc.add_point("B", -0.5, 0.2))
        C = np.array(sc.add_point("C", 4.9, 0.6))

        # 1. Trung điểm & giao điểm hai đường thẳng
        M_ab = np.array(sc.midpoint("A", "B", name="M"))
        self.assertLess(np.linalg.norm(M_ab - 0.5 * (A + B)), 1e-12)
        inter = np.array(sc.intersection_line_line((0, 0), (4, 4), (0, 4), (4, 0)))
        self.assertLess(np.linalg.norm(inter - np.array([2.0, 2.0])), 1e-12)

        # 2. Đường tròn ngoại tiếp: tâm O cách đều A, B, C (< 1e-9)
        O_xy, R = sc.circumcircle("A", "B", "C")
        O = np.array(O_xy)
        for v in (A, B, C):
            self.assertAlmostEqual(float(np.linalg.norm(O - v)), R, delta=1e-9)

        # 3. Đường tròn nội tiếp: tâm I cách đều 3 cạnh AB, BC, CA bằng r (< 1e-9)
        I_xy, r_in = sc.incircle("A", "B", "C")
        I = np.array(I_xy)
        for p1, p2 in ((A, B), (B, C), (C, A)):
            foot = np.array(sc.perpendicular_foot(I, p1, p2))
            self.assertAlmostEqual(float(np.linalg.norm(I - foot)), r_in, delta=1e-9)

        # 4. Chân đường cao D vuông góc cạnh đối BC và nằm trên đường thẳng BC (< 1e-9)
        D = np.array(sc.perpendicular_foot("A", "B", "C", name="D"))
        self.assertAlmostEqual(float(np.dot(A - D, C - B)), 0.0, delta=1e-9)
        cross_collinear = (D[0] - B[0]) * (C[1] - B[1]) - (D[1] - B[1]) * (C[0] - B[0])
        self.assertAlmostEqual(cross_collinear, 0.0, delta=1e-9)

        # 5. Trực tâm H & Trọng tâm G thỏa đường thẳng Euler: H - O = 3(G - O) và AH ⊥ BC
        H = np.array(sc.orthocenter("A", "B", "C", name="H"))
        G = np.array(sc.centroid("A", "B", "C", name="G"))
        self.assertAlmostEqual(float(np.dot(H - A, C - B)), 0.0, delta=1e-9)
        self.assertLess(float(np.linalg.norm((H - O) - 3.0 * (G - O))), 1e-9)

        # 6. Giao điểm đường thẳng - đường tròn và đường tròn - đường tròn
        lc_pts = sc.intersection_line_circle((0, 0), (1, 0), (0, 0), 2.5)
        self.assertEqual(len(lc_pts), 2)
        for pt in lc_pts:
            self.assertAlmostEqual(math.hypot(pt[0], pt[1]), 2.5, delta=1e-9)

        cc_pts = sc.intersection_circle_circle((0, 0), 5.0, (6, 0), 5.0)
        self.assertEqual(len(cc_pts), 2)
        for pt in cc_pts:
            self.assertAlmostEqual(math.hypot(pt[0], pt[1]), 5.0, delta=1e-9)
            self.assertAlmostEqual(math.hypot(pt[0] - 6.0, pt[1]), 5.0, delta=1e-9)

        # 7. Tiếp tuyến kẻ từ điểm ngoài P tới đường tròn: bán kính vuông góc tiếp tuyến (< 1e-9)
        P_ext = np.array([7.5, 2.0])
        t_pts = sc.tangent_points(P_ext, O, R)
        self.assertEqual(len(t_pts), 2)
        for tp in t_pts:
            T = np.array(tp)
            self.assertAlmostEqual(float(np.linalg.norm(T - O)), R, delta=1e-9)
            self.assertAlmostEqual(float(np.dot(T - O, T - P_ext)), 0.0, delta=1e-9)

        # 8. Bao lồi ConvexHull bỏ điểm nằm trong
        hull = sc.convex_hull_polygon([(0, 0), (4, 0), (4, 4), (0, 4), (2, 2), (1.5, 2.5)])
        self.assertEqual(len(hull), 4)

    def test_angular_label_repulsion_picks_largest_gap(self) -> None:
        # Hai tia ở 0 rad và pi/2 rad -> khe lớn nhất từ pi/2 tới 2*pi (270 độ), phân giác là 5*pi/4
        ang = gp.compute_repelled_label_angle([0.0, math.pi / 2.0])
        self.assertAlmostEqual(ang, 1.25 * math.pi, delta=1e-6)

    def test_render_2d_euclidean_and_analytic_pngs(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            p_euclid = Path(tmpdir) / "euclid_2d.png"
            gp.build_demo_euclidean_2d(str(p_euclid), dpi=300)
            self.assertTrue(p_euclid.is_file())
            self.assertGreater(p_euclid.stat().st_size, 10_000)
            with Image.open(p_euclid) as img:
                img.verify()

            # Hình giải tích có hệ trục, đường cong hàm số, tô miền tích phân, vector, ticks
            sc = gp.GeometryScene2D()
            sc.enable_axes(xlabel="$x$", ylabel="$y$", grid=True)
            sc.add_function_curve(lambda x: 0.25 * x**2, (-1.0, 3.5), label=r"$y = \frac{1}{4}x^2$")
            xs = np.linspace(0.5, 2.5, 100)
            sc.shade_between(xs, 0.0, 0.25 * xs**2, label=r"$\int_{0.5}^{2.5} \frac{1}{4}x^2\,dx$")
            sc.add_point("P", 2.0, 1.0)
            sc.add_point("Q", 0.5, 0.0625)
            sc.add_segment("P", "Q", ticks=2, style="dashed")
            sc.add_line((0.0, 0.0), (1.0, 0.5), style="dotted", label="$d$")
            sc.add_ray((0.0, 0.0), (1.0, 0.0), arrow=True)
            sc.add_arc((0.0, 0.0), 1.0, 0.0, 60.0)
            sc.add_vector((0.0, 0.0), "P", label=r"$\vec{v}$")
            p_analytic = Path(tmpdir) / "analytic_2d.png"
            sc.render(str(p_analytic), dpi=200, title="Minh họa tích phân xác định")
            self.assertGreater(p_analytic.stat().st_size, 10_000)
            with Image.open(p_analytic) as img:
                img.verify()

    def test_2d_degenerate_guards_and_3d_auto_occlusion(self) -> None:
        sc = gp.GeometryScene2D()
        with self.assertRaises(ValueError):
            sc.intersection_line_line((0, 0), (1, 1), (0, 1), (1, 2))
        with self.assertRaises(ValueError):
            sc.circumcircle((0, 0), (1, 1), (2, 2))
        with self.assertRaises(ValueError):
            sc.incircle((0, 0), (1, 1), (2, 2))
        self.assertEqual(sc.tangent_points((0.1, 0.1), (0, 0), 2.0), [])

        # Tứ diện dựng thủ công bằng add_vertex + add_face + đoạn phụ trợ tự phát hiện che khuất
        tet = gp.GeometryScene3D()
        tet.add_vertex("A", 0.0, 0.0, 0.0)
        tet.add_vertex("B", 3.0, 0.0, 0.0)
        tet.add_vertex("C", 1.2, 2.8, 0.0)
        tet.add_vertex("S", 1.1, 0.9, 3.0)
        tet.add_face(["A", "B", "C"])
        tet.add_face(["S", "A", "B"])
        tet.add_face(["S", "B", "C"])
        tet.add_face(["S", "C", "A"])
        tet.add_auxiliary_segment("S", (1.4, 0.9, 0.0), dashed=None)
        edges = tet.classify_edges(elev=22.0, azim=-58.0)
        self.assertIn("solid", edges.values())
        self.assertIn("dashed", edges.values())

    def test_3d_hidden_edge_detection_and_render(self) -> None:
        sc = gp.GeometryScene3D()
        base = [("A", 0, 0, 0), ("B", 3, 0, 0), ("C", 3, 3, 0), ("D", 0, 3, 0)]
        sc.build_pyramid(("S", 0, 0, 3.4), base)

        edges = sc.classify_edges(elev=23.0, azim=-72.0)
        solid_edges = {k for k, v in edges.items() if v == "solid"}
        dashed_edges = {k for k, v in edges.items() if v == "dashed"}
        self.assertTrue(len(solid_edges) > 0, "Phải có các cạnh nhìn thấy (solid)")
        self.assertTrue(len(dashed_edges) > 0, "Phải có các cạnh khuất (dashed)")
        self.assertEqual(dashed_edges, {("A", "D"), ("C", "D"), ("D", "S")})
        self.assertEqual(solid_edges, {("A", "B"), ("A", "S"), ("B", "C"), ("B", "S"), ("C", "S")})

        # Lăng trụ 3D cũng phân loại rõ cả solid và dashed
        prism = gp.GeometryScene3D()
        prism.build_prism([("A", 0, 0, 0), ("B", 2.5, 0, 0), ("C", 1.2, 2.2, 0)], (0.4, 0.3, 2.8))
        p_edges = prism.classify_edges(elev=22.0, azim=-58.0)
        self.assertIn("solid", p_edges.values())
        self.assertIn("dashed", p_edges.values())

        with tempfile.TemporaryDirectory() as tmpdir:
            p_pyr = Path(tmpdir) / "pyramid_3d.png"
            gp.build_demo_pyramid_3d(str(p_pyr), dpi=300)
            self.assertGreater(p_pyr.stat().st_size, 10_000)
            with Image.open(p_pyr) as img:
                img.verify()

            p_prism = Path(tmpdir) / "prism_3d.png"
            prism.render(str(p_prism), dpi=200)
            self.assertGreater(p_prism.stat().st_size, 10_000)
            with Image.open(p_prism) as img:
                img.verify()

    def test_tikz_fallback_when_tex_unavailable(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_png = Path(tmpdir) / "tikz_fallback.png"
            with mock.patch("shutil.which", return_value=None):
                res = gp.render_tikz_or_fallback(
                    tikz_code=r"\begin{tikzpicture}\draw (0,0) -- (2,0) -- (1,2) -- cycle;\end{tikzpicture}",
                    out_png=str(out_png),
                    fallback_builder=gp.build_demo_euclidean_2d,
                    dpi=200,
                )
            self.assertEqual(res["backend"], "matplotlib_stix_fallback")
            self.assertFalse(res["tex_available"])
            self.assertEqual(res["png"], str(out_png))
            self.assertGreater(out_png.stat().st_size, 10_000)
            with Image.open(out_png) as img:
                img.verify()


if __name__ == "__main__":
    unittest.main()
