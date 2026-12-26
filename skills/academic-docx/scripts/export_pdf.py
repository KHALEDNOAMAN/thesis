"""
Xuất tệp DOCX sang PDF vector chất lượng cao thông qua Microsoft Word COM.

Chức năng chính:
- Mở một tệp .docx duy nhất trong Word COM (ẩn giao diện, tắt cảnh báo) với bọc an toàn
  resilience.safe_word_com_call / atomic_docx_operation chống treo RPC và hỏng tệp gốc.
- Đồng bộ thuộc tính Author, Title, Subject trước khi lưu để PDF /Info sạch và đầy đủ.
- Cập nhật toàn bộ trường STYLEREF/SEQ (Caption), Table of Figures, Table of Tables,
  Table of Contents, Header và Footer qua 2 lượt Repaginate để số trang khớp tuyệt đối.
- Xuất PDF vector kèm bookmark tiêu đề (IncludeDocProps=True, CreateBookmarks=1).
- Chạy sanitize_docx_package() ngay sau khi đóng Word để loại bỏ customXml, ZOTERO_PREF
  và font CJK fallback còn sót trong .docx.
- Tùy chọn --verify-pdf chạy CrossVerifier.verify_docx_vs_pdf(docx_path, pdf_path) ngay sau xuất.
"""
import argparse
from contextlib import contextmanager
import json
import os
import sys
import time

# Luôn nạp module cùng thư mục scripts/ của plugin thay vì hardcode đường dẫn cũ
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from omml_builder import sanitize_docx_package

try:
    from resilience import CrossVerifier, atomic_docx_operation, safe_word_com_call
    _HAS_RESILIENCE = True
except ImportError:
    _HAS_RESILIENCE = False
    CrossVerifier = None

    @contextmanager
    def atomic_docx_operation(docx_path: str, fallback_suffix: str = "_Updated"):
        """Fallback tối thiểu khi chạy export_pdf.py độc lập không kèm resilience.py."""
        yield docx_path

    def safe_word_com_call(fn, timeout_seconds: int = 120, max_attempts: int = 2, cleanup_dir: str | None = None):
        """Fallback tối thiểu gọi trực tiếp hàm Word COM khi không có resilience.py."""
        return fn()


def _print_verification_summary(report: dict) -> None:
    """In tóm tắt dễ đọc kết quả đối chiếu chéo DOCX <-> PDF từ CrossVerifier."""
    if not isinstance(report, dict):
        print(f"[VERIFY-PDF] Kết quả: {report}", flush=True)
        return
    passed = report.get("passed", report.get("ok"))
    status = "PASS" if passed else ("FAIL" if passed is False else "DONE")
    pages = report.get("page_count", report.get("pdf_pages", "?"))
    author_ok = report.get("author_match", report.get("author_ok", "?"))
    cap_ok = report.get("caption_match", "?")
    bad_tokens = report.get("bad_token_hits", report.get("bad_tokens", []))
    cjk_fonts = report.get("cjk_font_hits", report.get("cjk_fonts", []))
    print(
        f"[VERIFY-PDF] {status} | pages={pages} | author_ok={author_ok} | caption_match={cap_ok} "
        f"| bad_tokens={len(bad_tokens) if isinstance(bad_tokens, (list, tuple, set)) else bad_tokens} "
        f"| cjk_fonts={len(cjk_fonts) if isinstance(cjk_fonts, (list, tuple, set)) else cjk_fonts}",
        flush=True,
    )
    issues = report.get("errors") or report.get("issues") or []
    if issues:
        for item in issues[:10]:
            print(f"    - {item}", flush=True)
    else:
        compact = {
            k: v
            for k, v in report.items()
            if k not in ("issues", "errors", "fonts", "docx_heading1", "matched_headings")
        }
        try:
            print(f"[VERIFY-PDF] Details: {json.dumps(compact, ensure_ascii=False)}", flush=True)
        except TypeError:
            print(f"[VERIFY-PDF] Details: {compact}", flush=True)


def export_one(
    docx_path: str,
    pdf_path: str,
    author: str = "",
    title: str = "",
    subject: str = "",
    total_minutes: int = 180,
    revision: int = 12,
    sanitize: bool = True,
    verify_pdf: bool = False,
    timeout_seconds: int = 120,
    max_attempts: int = 2,
    read_only: bool = False,
    as_is: bool = False,
) -> dict | None:
    """Mở một tệp DOCX qua Word COM, cập nhật trường động (hoặc giữ nguyên ở --as-is) và xuất PDF chuẩn."""
    import win32com.client as win32

    if as_is:
        read_only = True

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)

    if not os.path.isfile(abs_docx):
        raise FileNotFoundError(f"Không tìm thấy tệp DOCX đầu vào: {abs_docx}")

    pdf_dir = os.path.dirname(abs_pdf)
    if pdf_dir:
        os.makedirs(pdf_dir, exist_ok=True)

    # Chế độ chỉ đọc (--read-only / --as-is): bảo vệ tuyệt đối tệp gốc không ghi đè byte nào trên ổ đĩa
    if read_only:
        def _word_com_readonly_export() -> None:
            word = None
            doc = None
            try:
                word = win32.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                doc = word.Documents.Open(abs_docx, ReadOnly=True)
                time.sleep(0.5)
                if not as_is:
                    doc.Fields.Update()
                    doc.Repaginate()
                    for i in range(1, doc.TablesOfFigures.Count + 1):
                        doc.TablesOfFigures(i).Update()
                    for i in range(1, doc.TablesOfContents.Count + 1):
                        doc.TablesOfContents(i).Update()
                    doc.Repaginate()
                doc.ExportAsFixedFormat(
                    OutputFileName=abs_pdf,
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    IncludeDocProps=True,
                    CreateBookmarks=1,
                )
                mode_lbl = "AS-IS READ-ONLY" if as_is else "READ-ONLY"
                print(f"[EXPORTED {mode_lbl}] {abs_pdf} ({os.path.getsize(abs_pdf):,} bytes)", flush=True)
            finally:
                if doc is not None:
                    try:
                        doc.Close(SaveChanges=False)
                    except Exception:
                        pass
                if word is not None:
                    try:
                        word.Quit()
                    except Exception:
                        pass

        safe_word_com_call(
            _word_com_readonly_export,
            timeout_seconds=timeout_seconds,
            max_attempts=max_attempts,
            cleanup_dir=pdf_dir or os.path.dirname(abs_docx),
        )
        if verify_pdf and CrossVerifier is not None:
            report = CrossVerifier().verify_docx_vs_pdf(abs_docx, abs_pdf)
            _print_verification_summary(report)
            return report
        return None

    final_docx = abs_docx
    with atomic_docx_operation(abs_docx) as guarded_path:
        target_docx = os.path.abspath(str(guarded_path)) if guarded_path else abs_docx

        def _word_com_export() -> None:
            word = None
            doc = None
            try:
                word = win32.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0  # wdAlertsNone

                doc = word.Documents.Open(target_docx, ReadOnly=False)
                time.sleep(0.5)

                # Đồng bộ metadata trước khi lưu và xuất PDF để /Info trong PDF không bị trống /Author
                try:
                    doc.BuiltInDocumentProperties("Author").Value = author
                    doc.BuiltInDocumentProperties("Title").Value = title
                    if subject:
                        doc.BuiltInDocumentProperties("Subject").Value = subject
                except Exception as exc:
                    print(f"[WARN] Không thể ghi BuiltInDocumentProperties trong Word: {exc}", flush=True)

                # Lượt 1: Cập nhật caption STYLEREF/SEQ trước khi tính lại trang và tạo TOC/TOF
                doc.Fields.Update()
                doc.Repaginate()

                tof_count = doc.TablesOfFigures.Count
                toc_count = doc.TablesOfContents.Count
                print(f"[INFO] {os.path.basename(target_docx)}: {toc_count} TOC, {tof_count} TOF", flush=True)

                for i in range(1, tof_count + 1):
                    doc.TablesOfFigures(i).Update()
                for i in range(1, toc_count + 1):
                    doc.TablesOfContents(i).Update()

                doc.Fields.Update()
                for sec in doc.Sections:
                    for hdr_idx in (1, 2, 3):
                        try:
                            sec.Headers(hdr_idx).Range.Fields.Update()
                            sec.Footers(hdr_idx).Range.Fields.Update()
                        except Exception:
                            pass

                # Lượt 2: Tính lại số trang lần cuối để đồng bộ số trang trong TOC và Danh mục Hình/Bảng
                doc.Repaginate()
                for i in range(1, tof_count + 1):
                    doc.TablesOfFigures(i).UpdatePageNumbers()
                for i in range(1, toc_count + 1):
                    doc.TablesOfContents(i).UpdatePageNumbers()

                doc.Save()
                print(f"[SAVED] {target_docx}", flush=True)

                # IncludeDocProps=True đảm bảo PDF giữ /Author và /Title sạch của sinh viên
                doc.ExportAsFixedFormat(
                    OutputFileName=abs_pdf,
                    ExportFormat=17,  # wdExportFormatPDF
                    OpenAfterExport=False,
                    OptimizeFor=0,  # wdExportOptimizeForPrint
                    IncludeDocProps=True,
                    CreateBookmarks=1,  # wdExportCreateHeadingBookmarks
                )
                print(f"[EXPORTED] {abs_pdf} ({os.path.getsize(abs_pdf):,} bytes)", flush=True)
            finally:
                if doc is not None:
                    try:
                        doc.Close(SaveChanges=False)
                    except Exception:
                        pass
                if word is not None:
                    try:
                        word.Quit()
                    except Exception:
                        pass

        safe_word_com_call(
            _word_com_export,
            timeout_seconds=timeout_seconds,
            max_attempts=max_attempts,
            cleanup_dir=os.path.dirname(abs_docx),
        )

        # Đảm bảo sau khi Word lưu không để lọt customXml, ZOTERO_PREF hay font CJK trong .docx
        if sanitize:
            sanitize_docx_package(
                target_docx,
                author=author,
                title=title,
                subject=subject,
                total_time_minutes=total_minutes,
                revision=revision,
            )
            print(f"[SANITIZED] {target_docx}", flush=True)

    # Sau khi atomic_docx_operation commit, lấy đúng đường dẫn cuối cùng (gốc hoặc _Updated.docx)
    committed_path = getattr(guarded_path, "final_path", abs_docx)
    if committed_path and os.path.isfile(committed_path):
        final_docx = os.path.abspath(str(committed_path))
    else:
        final_docx = abs_docx

    if verify_pdf:
        if CrossVerifier is None:
            print("[WARN] Không tìm thấy resilience.CrossVerifier để chạy --verify-pdf.", flush=True)
            return None
        verifier = CrossVerifier()
        report = verifier.verify_docx_vs_pdf(final_docx, abs_pdf)
        _print_verification_summary(report)
        return report
    return None


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Cập nhật trường động và xuất DOCX sang PDF chuẩn qua Microsoft Word COM (có bảo vệ resilience, chế độ chỉ đọc & kiểm chứng chéo)."
    )
    parser.add_argument("docx_pos", nargs="?", default=None, help="Đường dẫn tệp .docx đầu vào (vị trí tùy chọn).")
    parser.add_argument("--docx", "--target", dest="docx", default=None, help="Đường dẫn tệp .docx đầu vào.")
    parser.add_argument("--pdf", required=True, help="Đường dẫn tệp .pdf đầu ra.")
    parser.add_argument("--author", default="", help="Tên tác giả / nhóm sinh viên ghi vào metadata (bắt buộc khi không dùng --read-only/--as-is).")
    parser.add_argument("--title", default="", help="Tiêu đề tài liệu ghi vào metadata (bắt buộc khi không dùng --read-only/--as-is).")
    parser.add_argument("--subject", default="", help="Mã môn học hoặc chủ đề (tùy chọn).")
    parser.add_argument("--total-minutes", type=int, default=180, help="Tổng thời gian chỉnh sửa (phút) trong app.xml.")
    parser.add_argument("--revision", type=int, default=12, help="Số lần chỉnh sửa trong core.xml.")
    parser.add_argument(
        "--read-only",
        action="store_true",
        help="Mở .docx ở chế độ ReadOnly=True và xuất PDF mà không sửa hay ghi đè bất kỳ byte nào lên tệp .docx gốc.",
    )
    parser.add_argument(
        "--as-is",
        action="store_true",
        help="Xuất PDF giữ nguyên trạng 100%% (ReadOnly=True, không tự gọi UpdateFields hay sanitize) phục vụ kiểm toán/phản biện.",
    )
    parser.add_argument(
        "--no-sanitize",
        action="store_true",
        help="Bỏ qua bước sanitize_docx_package() sau khi xuất PDF.",
    )
    parser.add_argument(
        "--verify-pdf",
        action="store_true",
        help="Gọi CrossVerifier.verify_docx_vs_pdf(docx, pdf) ngay sau khi xuất và in tóm tắt kiểm chứng chéo.",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=120,
        help="Thời gian chờ tối đa (giây) cho lệnh Word COM (mặc định: 120).",
    )
    args = parser.parse_args(argv)
    chosen_docx = args.docx or args.docx_pos
    if not chosen_docx:
        parser.error("Vui lòng truyền đường dẫn tệp .docx (qua --docx / --target hoặc đối số vị trí).")
    args.docx = chosen_docx
    if not (args.read_only or args.as_is) and (not args.author or not args.title):
        parser.error("Chế độ xuất chuẩn yêu cầu --author và --title (hoặc dùng --read-only / --as-is khi kiểm toán tệp gốc).")
    return args


def main(argv: list[str] | None = None) -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)
    export_one(
        docx_path=args.docx,
        pdf_path=args.pdf,
        author=args.author,
        title=args.title,
        subject=args.subject,
        total_minutes=args.total_minutes,
        revision=args.revision,
        sanitize=not (args.no_sanitize or args.read_only or args.as_is),
        verify_pdf=args.verify_pdf,
        timeout_seconds=args.timeout,
        read_only=args.read_only,
        as_is=args.as_is,
    )


if __name__ == "__main__":
    main()
