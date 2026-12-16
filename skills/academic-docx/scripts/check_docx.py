"""
Công cụ kiểm tra chất lượng tệp .docx trước khi xuất PDF (Pre-flight DOCX Auditor).

Các hạng mục kiểm tra tự động:
1. Run văn bản thiếu thuộc tính w:eastAsia hoặc chứa font CJK fallback (YuGothic, MS Gothic...).
2. Dấu gạch ngang dài em-dash (—) và en-dash (–) xuất hiện trong văn xuôi.
3. Sáo ngữ AI tiếng Việt & tiếng Anh (đọc tự động từ references/style_de_ai.md) và nhãn khuôn mẫu lặp.
4. Heading bị nhảy cóc cấp (ví dụ từ Heading 1 nhảy thẳng sang Heading 3).
5. Chú thích Hình/Bảng (Caption) gõ tĩnh thay vì dùng trường động SEQ/STYLEREF.
6. Bảng dữ liệu có viền (từ 2 hàng, 2 cột trở lên) thiếu <w:tblHeader/>.
7. Đoạn trống liên tiếp (từ 2 đoạn trống trở lên, tạo khoảng hở bằng phím Enter).
8. Chuỗi placeholder sót từ template mẫu hoặc lỗi trường Word.
"""
import argparse
import pathlib
import re
import sys
import zipfile
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"

CJK_FONTS = (
    "Yu Gothic",
    "YuGothic",
    "Yu Mincho",
    "MS Gothic",
    "MS Mincho",
    "MS PGothic",
    "MS PMincho",
    "ＭＳ ゴシック",
    "ＭＳ 明朝",
)
CJK_RE = re.compile("|".join(re.escape(f) for f in CJK_FONTS), re.IGNORECASE)

DEFAULT_CLICHES = [
    "đóng vai trò then chốt",
    "không thể phủ nhận",
    "có thể thấy rõ ràng rằng",
    "từ đó ta có thể dễ dàng nhận thấy",
    "một cách toàn diện",
    "một cách chi tiết và chặt chẽ",
    "tổng kết lại",
    "đáng chú ý là",
    "cần lưu ý rằng",
    "vô cùng quan trọng",
    "mang tính nền tảng",
    "delve",
    "delves",
    "tapestry",
    "furthermore",
    "moreover",
    "notably",
    "crucially",
    "it is worth noting",
    "it is important to note",
    "in conclusion",
    "comprehensive",
    "meticulously",
    "seamlessly",
    "plays a pivotal role",
    "paramount",
    "underscores",
    "leveraging",
    "pivotal",
    "nuanced",
    "multifaceted",
    "intricate",
]

ROBOTIC_WRAPPER_RE = re.compile(r"(kiến thức nền\s*\(|background knowledge\s*\()", re.IGNORECASE)

PLACEHOLDER_TOKENS = [
    "TÊN ĐỀ TÀI",
    "Họ và tên sinh viên",
    "STUDENT NAME",
    "STUDENT ID",
    "PLACEHOLDER",
    "Lorem ipsum",
    "Error!",
    "Bookmark not defined",
    "No table of figures",
    "MSc.",
    "TODO",
    "TBD",
    "[ Chèn ảnh",
    "[Chèn ảnh",
]

CAPTION_PREFIX_RE = re.compile(r"^(Hình|Bảng|Figure|Table)\s+\d+(?:\.\d+)?\s*:", re.IGNORECASE)
HEADING_STYLE_RE = re.compile(r"^Heading\s*([1-9])$", re.IGNORECASE)


def load_cliches_from_style_doc(style_doc_path: pathlib.Path) -> list[str]:
    """Đọc danh sách cụm từ sáo ngữ AI bọc trong dấu backtick tại mục 3 của style_de_ai.md."""
    if not style_doc_path.is_file():
        return list(DEFAULT_CLICHES)

    text = style_doc_path.read_text(encoding="utf-8")
    sec_match = re.search(r"##\s*3\.\s*Danh sách cấm sáo ngữ AI.*?(?=\n##\s*4\.|\Z)", text, re.S)
    if not sec_match:
        return list(DEFAULT_CLICHES)

    raw_phrases = re.findall(r"`([^`]+)`", sec_match.group(0))
    # Bỏ qua các từ nối đơn lẻ mang tính lưu ý mật độ lặp (như "Hơn thế nữa,", "Bên cạnh đó,", "Ngoài ra,", "Do đó,")
    stop_connectors = {"hơn thế nữa,", "bên cạnh đó,", "ngoài ra,", "do đó,", "nhìn chung", "tối ưu hóa"}
    cliches = []
    for ph in raw_phrases:
        cleaned = ph.strip()
        if len(cleaned) >= 4 and cleaned.lower() not in stop_connectors:
            if cleaned.lower() not in [c.lower() for c in cliches]:
                cliches.append(cleaned)
    return cliches or list(DEFAULT_CLICHES)


def _para_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.findall(f".//{W}t"))


def _para_style(p_el) -> str:
    pPr = p_el.find(f"{W}pPr")
    if pPr is None:
        return ""
    pStyle = pPr.find(f"{W}pStyle")
    return pStyle.get(f"{W}val", "") if pStyle is not None else ""


def _para_has_non_text_content(p_el) -> bool:
    for tag in (f"{W}drawing", f"{W}pict", f"{W}br", f"{M}oMath", f"{M}oMathPara"):
        if p_el.find(f".//{tag}") is not None:
            return True
    pPr = p_el.find(f"{W}pPr")
    if pPr is not None and (pPr.find(f"{W}sectPr") is not None or pPr.find(f"{W}pageBreakBefore") is not None):
        return True
    return False


def _table_has_visible_borders(tbl_el) -> bool:
    tblPr = tbl_el.find(f"{W}tblPr")
    if tblPr is None:
        return False
    bdr = tblPr.find(f"{W}tblBorders")
    if bdr is None:
        # Không khai báo tblBorders trực tiếp có thể thừa kế style bảng có viền
        return tblPr.find(f"{W}tblStyle") is not None
    vals = {child.get(f"{W}val", "none") for child in bdr}
    return any(v not in ("none", "nil", "") for v in vals)


def check_docx(
    docx_path: pathlib.Path,
    cliches: list[str],
    allow_header_emdash: bool = False,
) -> dict[str, list[str]]:
    """Chạy toàn bộ kiểm tra trên một tệp .docx và trả về từ điển nhóm lỗi/cảnh báo."""
    if not docx_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp DOCX: {docx_path}")

    issues: dict[str, list[str]] = {
        "eastAsia_and_cjk_fonts": [],
        "em_en_dash": [],
        "ai_cliches": [],
        "heading_hierarchy": [],
        "static_captions": [],
        "tables_missing_tblHeader": [],
        "consecutive_empty_paras": [],
        "placeholders": [],
    }

    with zipfile.ZipFile(docx_path, "r") as zin:
        xml_parts = [
            name for name in zin.namelist()
            if name == "word/document.xml"
            or re.match(r"^word/(header|footer)\d*\.xml$", name)
        ]
        # Kiểm tra bảng font toàn cục trong fontTable.xml / styles.xml
        for aux_name in ("word/fontTable.xml", "word/styles.xml", "word/theme/theme1.xml"):
            if aux_name in zin.namelist():
                raw = zin.read(aux_name).decode("utf-8", errors="ignore")
                found_cjk = sorted({m.group(0) for m in CJK_RE.finditer(raw)})
                if found_cjk:
                    issues["eastAsia_and_cjk_fonts"].append(
                        f"{aux_name}: phát hiện khai báo font CJK fallback {found_cjk}"
                    )

        doc_root = etree.fromstring(zin.read("word/document.xml"))

        # 1. Kiểm tra rFonts/eastAsia trên tất cả run có chữ trong document/header/footer
        missing_ea_count = 0
        missing_ea_samples: list[str] = []
        for part_name in xml_parts:
            root = doc_root if part_name == "word/document.xml" else etree.fromstring(zin.read(part_name))
            for r in root.findall(f".//{W}r"):
                txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
                if not txt.strip():
                    continue
                rPr = r.find(f"{W}rPr")
                rFonts = rPr.find(f"{W}rFonts") if rPr is not None else None
                if rFonts is None or not rFonts.get(f"{W}eastAsia"):
                    missing_ea_count += 1
                    if len(missing_ea_samples) < 5:
                        missing_ea_samples.append(f"{part_name}: {txt.strip()[:40]!r}")
                else:
                    ea_val = rFonts.get(f"{W}eastAsia", "")
                    if CJK_RE.search(ea_val):
                        issues["eastAsia_and_cjk_fonts"].append(
                            f"{part_name}: run {txt.strip()[:30]!r} dùng w:eastAsia={ea_val!r}"
                        )
        if missing_ea_count:
            issues["eastAsia_and_cjk_fonts"].append(
                f"{missing_ea_count} run có chữ bị thiếu thuộc tính w:eastAsia (ví dụ: {', '.join(missing_ea_samples)})"
            )

        body = doc_root.find(f"{W}body")
        if body is None:
            return issues

        # Duyệt tuần tự các phần tử trực tiếp trong body
        prev_heading_level = 0
        empty_streak = 0
        para_idx = 0
        tbl_idx = 0

        for child in body:
            tag = etree.QName(child).localname
            if tag == "p":
                para_idx += 1
                txt = _para_text(child)
                stripped = txt.strip()
                style_val = _para_style(child)

                # 7. Đoạn trống liên tiếp
                if not stripped and not _para_has_non_text_content(child):
                    empty_streak += 1
                    if empty_streak == 2:
                        issues["consecutive_empty_paras"].append(
                            f"Đoạn #{para_idx - 1}..#{para_idx}: có từ 2 đoạn trống liên tiếp trở lên"
                        )
                else:
                    empty_streak = 0

                if not stripped:
                    continue

                # 4. Heading bỏ cấp
                hm = HEADING_STYLE_RE.match(style_val)
                if hm:
                    lvl = int(hm.group(1))
                    # Không tính heading unnumbered (numId=0) vào lỗi bậc chương trừ khi nhảy bậc bất thường
                    if prev_heading_level == 0 and lvl > 1:
                        issues["heading_hierarchy"].append(
                            f"Đoạn #{para_idx} ({style_val}): bắt đầu trực tiếp ở cấp {lvl} trước khi có Heading 1 ({stripped[:60]!r})"
                        )
                    elif prev_heading_level > 0 and lvl > prev_heading_level + 1:
                        issues["heading_hierarchy"].append(
                            f"Đoạn #{para_idx} ({style_val}): nhảy cấp từ Heading {prev_heading_level} sang Heading {lvl} ({stripped[:60]!r})"
                        )
                    prev_heading_level = lvl

                # 5. Caption không phải trường động
                is_caption_style = style_val.lower() == "caption"
                is_caption_text = bool(CAPTION_PREFIX_RE.match(stripped))
                if is_caption_style or is_caption_text:
                    has_field = (
                        child.find(f".//{W}fldSimple") is not None
                        or child.find(f".//{W}fldChar") is not None
                    )
                    if not has_field:
                        issues["static_captions"].append(
                            f"Đoạn #{para_idx}: chú thích gõ tĩnh không có field SEQ/STYLEREF ({stripped[:70]!r})"
                        )

                # 2. Em-dash / En-dash trong văn xuôi
                if "\u2014" in stripped or "\u2013" in stripped:
                    is_profile_b_hdr = allow_header_emdash and para_idx == 1 and "MSSV" in stripped
                    if not is_profile_b_hdr:
                        issues["em_en_dash"].append(
                            f"Đoạn #{para_idx}: chứa dấu gạch ngang dài (—/–): {stripped[:80]!r}"
                        )

                # 3. Sáo ngữ AI & nhãn khuôn mẫu
                low = stripped.lower()
                for ph in cliches:
                    ph_low = ph.lower()
                    if re.search(rf"(?<!\w){re.escape(ph_low)}(?!\w)", low):
                        issues["ai_cliches"].append(
                            f"Đoạn #{para_idx}: chứa sáo ngữ {ph!r} trong {stripped[:80]!r}"
                        )
                if ROBOTIC_WRAPPER_RE.search(stripped):
                    issues["ai_cliches"].append(
                        f"Đoạn #{para_idx}: dùng nhãn khuôn mẫu lặp Kiến thức nền/Background knowledge ({stripped[:80]!r})"
                    )

                # 8. Placeholder sót
                for tok in PLACEHOLDER_TOKENS:
                    if tok.lower() in low:
                        issues["placeholders"].append(
                            f"Đoạn #{para_idx}: phát hiện placeholder {tok!r} ({stripped[:80]!r})"
                        )

            elif tag == "tbl":
                empty_streak = 0
                tbl_idx += 1
                rows = child.findall(f"{W}tr")
                ncols = len(rows[0].findall(f"{W}tc")) if rows else 0

                # 6. Bảng dữ liệu >=2 hàng, >=2 cột có viền phải có <w:tblHeader/>
                if len(rows) >= 2 and ncols >= 2 and _table_has_visible_borders(child):
                    trPr = rows[0].find(f"{W}trPr")
                    if trPr is None or trPr.find(f"{W}tblHeader") is None:
                        first_txt = _para_text(rows[0]).strip()[:50]
                        issues["tables_missing_tblHeader"].append(
                            f"Bảng #{tbl_idx} ({len(rows)}x{ncols}): hàng tiêu đề thiếu <w:tblHeader/> ({first_txt!r})"
                        )

                # Quét văn bản trong ô bảng cho dấu —/–, sáo ngữ, placeholder
                for r_i, tr in enumerate(rows):
                    for cell_p in tr.findall(f".//{W}p"):
                        c_txt = _para_text(cell_p).strip()
                        if not c_txt:
                            continue
                        c_low = c_txt.lower()
                        for tok in PLACEHOLDER_TOKENS:
                            if tok.lower() in c_low:
                                issues["placeholders"].append(
                                    f"Bảng #{tbl_idx} hàng {r_i + 1}: phát hiện placeholder {tok!r} ({c_txt[:70]!r})"
                                )
                        for ph in cliches:
                            if re.search(rf"(?<!\w){re.escape(ph.lower())}(?!\w)", c_low):
                                issues["ai_cliches"].append(
                                    f"Bảng #{tbl_idx} hàng {r_i + 1}: chứa sáo ngữ {ph!r} ({c_txt[:70]!r})"
                                )

    return issues


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Kiểm tra chất lượng tệp .docx (font eastAsia, em/en-dash, sáo ngữ AI, heading, caption động, tblHeader, đoạn trống, placeholder)."
    )
    parser.add_argument("docx_files", nargs="+", help="Một hoặc nhiều tệp .docx cần kiểm tra.")
    parser.add_argument(
        "--style-de-ai",
        default=None,
        help="Đường dẫn tới style_de_ai.md (mặc định: ../references/style_de_ai.md).",
    )
    parser.add_argument(
        "--profile-b",
        action="store_true",
        help="Cho phép dấu em-dash (—) ở dòng 1 thông tin sinh viên theo mẫu Profile B (SV000001.docx).",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Thoát với mã lỗi 1 nếu phát hiện bất kỳ vấn đề nào.",
    )
    return parser.parse_args()


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()

    default_style = pathlib.Path(__file__).resolve().parent.parent / "references" / "style_de_ai.md"
    style_path = pathlib.Path(args.style_de_ai).resolve() if args.style_de_ai else default_style
    cliches = load_cliches_from_style_doc(style_path)

    total_issues_all = 0
    for raw_path in args.docx_files:
        p = pathlib.Path(raw_path).resolve()
        result = check_docx(p, cliches=cliches, allow_header_emdash=args.profile_b)
        total = sum(len(v) for v in result.values())
        total_issues_all += total

        print(f"\n=== CHECK DOCX: {p.name} (cliches_loaded={len(cliches)}) ===")
        for cat, items in result.items():
            status = "OK" if not items else f"FOUND {len(items)}"
            print(f"  [{status}] {cat}")
            for msg in items[:10]:
                print(f"      - {msg}")
            if len(items) > 10:
                print(f"      ... (+{len(items) - 10} mục khác)")
        print(f"  SUMMARY: {'CLEAN (0 issues)' if total == 0 else f'{total} issue(s) detected'}")

    if args.strict and total_issues_all > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
