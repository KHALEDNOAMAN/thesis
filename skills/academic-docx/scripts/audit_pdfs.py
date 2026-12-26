"""
Kiểm định trực quan và kiểm tra kỹ thuật tệp PDF học thuật bằng PyMuPDF (fitz).

Chức năng chính:
- In số trang, metadata PDF (/Author, /Title, /Subject, /Creator, /Producer).
- Liệt kê toàn bộ font nhúng trong PDF và cảnh báo ngay nếu có font CJK fallback
  (YuGothic, MS Gothic, MS Mincho, Yu Mincho).
- Quét chuỗi lỗi field Word và placeholder mẫu cũ (Error!, Bookmark not defined,
  No table of figures, MSc., PLACEHOLDER, Lorem ipsum, TÊN ĐỀ TÀI...).
- Tóm tắt dòng đầu/dòng cuối từng trang và xuất ảnh PNG từng trang để kiểm tra bằng mắt.
"""
import argparse
import pathlib
import re
import sys
from typing import Any
import fitz

_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

from integrity.ingest import verify_pdf_read_integrity  # noqa: E402

DEFAULT_BAD_TOKENS = [
    "Error!",
    "No table of figures",
    "Bookmark not defined",
    "MSc.",
    "PLACEHOLDER",
    "Lorem ipsum",
    "Tiêu đề",
    "TÊN ĐỀ TÀI",
    "Họ và tên sinh viên",
]

CJK_FALLBACK_PATTERNS = (
    "YuGothic",
    "Yu Gothic",
    "YuMincho",
    "Yu Mincho",
    "MSGothic",
    "MS Gothic",
    "MSMincho",
    "MS Mincho",
    "MSPGothic",
    "MS PGothic",
    "MSPMincho",
    "MS PMincho",
)
_CJK_RE = re.compile("|".join(re.escape(p) for p in CJK_FALLBACK_PATTERNS), re.IGNORECASE)


def audit_pdf(
    pdf_path: pathlib.Path,
    out_dir: pathlib.Path,
    bad_tokens: list[str],
    dpi: int = 130,
) -> tuple[list[tuple[int, str]], list[tuple[int, str]]]:
    """Kiểm tra một tệp PDF, xuất ảnh PNG các trang và trả về (bad_token_hits, cjk_font_hits)."""
    if not pdf_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp PDF: {pdf_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    read_preflight = verify_pdf_read_integrity(pdf_path)
    doc = fitz.open(pdf_path)
    try:
        meta = doc.metadata or {}
        print(f"\n=== AUDIT: {pdf_path.name} ({len(doc)} pages) ===")
        print(
            "  PDF Read Integrity (3-signal):"
            f" verdict={read_preflight['verdict']},"
            f" declared={read_preflight['declared_page_count']},"
            f" enumerated={read_preflight['enumerated_page_count']},"
            f" reader={read_preflight['reader_page_count']}"
        )
        if read_preflight.get("warnings"):
            print(f"  [WARN] PDF Read Preflight: {read_preflight['warnings']}")
        print(
            "  Metadata:"
            f" author={meta.get('author')!r},"
            f" title={meta.get('title')!r},"
            f" subject={meta.get('subject')!r},"
            f" creator={meta.get('creator')!r},"
            f" producer={meta.get('producer')!r}"
        )
        if not (meta.get("author") or "").strip():
            print("  [WARN] Trường /Author đang bị trống trong PDF metadata!")

        all_fonts: set[str] = set()
        cjk_hits: list[tuple[int, str]] = []
        token_hits: list[tuple[int, str]] = []

        for idx, page in enumerate(doc):
            page_no = idx + 1
            for font_info in page.get_fonts(full=True):
                font_name = font_info[3] or ""
                if font_name:
                    all_fonts.add(font_name)
                    if _CJK_RE.search(font_name):
                        cjk_hits.append((page_no, font_name))

            txt = page.get_text("text")
            lines = [line.strip() for line in txt.splitlines() if line.strip()]
            head = " | ".join(lines[:4])[:140]
            tail = lines[-1] if lines else ""
            print(f"  p.{page_no:02d} (tail={tail!r}): {head}")

            txt_low = txt.lower()
            for tok in bad_tokens:
                if tok.lower() in txt_low:
                    token_hits.append((page_no, tok))

            pix = page.get_pixmap(dpi=dpi)
            pix.save(str(out_dir / f"p{page_no:02d}.png"))

        print(f"  Fonts ({len(all_fonts)}): {sorted(all_fonts)}")
        print(f"  CJK FALLBACK FONTS: {cjk_hits}")
        print(f"  BAD TOKENS: {token_hits}")
        print(f"  PNGs saved to: {out_dir}")
        return token_hits, cjk_hits
    finally:
        doc.close()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Kiểm tra metadata, font, lỗi field và xuất ảnh PNG từng trang PDF."
    )
    parser.add_argument("pdfs", nargs="*", help="Một hoặc nhiều đường dẫn tệp PDF cần kiểm tra.")
    parser.add_argument(
        "--pdf",
        "--target",
        dest="pdf_opt",
        action="append",
        default=[],
        help="Alias tùy chọn cho đường dẫn tệp PDF cần kiểm tra.",
    )
    parser.add_argument(
        "--out",
        default=None,
        help="Thư mục lưu ảnh PNG đầu ra (mặc định: <thư mục chứa PDF>/_audit_<tên file>).",
    )
    parser.add_argument(
        "--json-out",
        default=None,
        help="Đường dẫn tệp .json lưu báo cáo kiểm định PDF có cấu trúc (tùy chọn).",
    )
    parser.add_argument(
        "--bad-tokens",
        nargs="*",
        default=[],
        help="Danh sách chuỗi cấm bổ sung ngoài bộ mặc định.",
    )
    parser.add_argument("--dpi", type=int, default=130, help="Độ phân giải DPI xuất ảnh PNG (mặc định: 130).")
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Trả về mã lỗi khác 0 nếu phát hiện BAD TOKENS hoặc CJK FALLBACK FONTS.",
    )
    args = parser.parse_args(argv)
    combined = list(args.pdfs or []) + list(args.pdf_opt or [])
    if not combined:
        parser.error("Vui lòng truyền ít nhất một tệp PDF (đối số vị trí hoặc --pdf / --target).")
    args.pdfs = combined
    return args


def main(argv: list[str] | None = None) -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)

    bad_tokens = list(DEFAULT_BAD_TOKENS)
    for extra in args.bad_tokens:
        if extra not in bad_tokens:
            bad_tokens.append(extra)

    any_issue = False
    multi = len(args.pdfs) > 1
    json_reports: list[dict[str, Any]] = []
    for raw_pdf in args.pdfs:
        pdf_path = pathlib.Path(raw_pdf).resolve()
        if args.out:
            base_out = pathlib.Path(args.out).resolve()
            out_dir = (base_out / pdf_path.stem) if multi else base_out
        else:
            out_dir = pdf_path.parent / f"_audit_{pdf_path.stem}"

        preflight = verify_pdf_read_integrity(pdf_path)
        token_hits, cjk_hits = audit_pdf(pdf_path, out_dir, bad_tokens=bad_tokens, dpi=args.dpi)
        has_err = bool(token_hits or cjk_hits or preflight.get("verdict") != "PASS")
        if token_hits or cjk_hits:
            any_issue = True
        json_reports.append(
            {
                "file": str(pdf_path),
                "file_name": pdf_path.name,
                "out_dir": str(out_dir),
                "read_integrity": preflight,
                "bad_token_hits": [{"page": pg, "token": tk} for pg, tk in token_hits],
                "cjk_font_hits": [{"page": pg, "font": fn} for pg, fn in cjk_hits],
                "passed": not has_err,
            }
        )

    if args.json_out:
        import json as _json
        jp = pathlib.Path(args.json_out).resolve()
        jp.parent.mkdir(parents=True, exist_ok=True)
        payload = json_reports[0] if len(json_reports) == 1 else {"files": json_reports}
        jp.write_text(_json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.strict and any_issue:
        sys.exit(1)


if __name__ == "__main__":
    main()
