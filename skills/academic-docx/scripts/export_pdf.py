"""
Xuất tệp DOCX sang PDF vector chất lượng cao thông qua Microsoft Word COM.

Chức năng chính:
- Mở một tệp .docx duy nhất trong Word COM (ẩn giao diện, tắt cảnh báo).
- Đồng bộ thuộc tính Author, Title, Subject trước khi lưu để PDF /Info sạch và đầy đủ.
- Cập nhật toàn bộ trường STYLEREF/SEQ (Caption), Table of Figures, Table of Tables,
  Table of Contents, Header và Footer qua 2 lượt Repaginate để số trang khớp tuyệt đối.
- Xuất PDF vector kèm bookmark tiêu đề (IncludeDocProps=True, CreateBookmarks=1).
- Chạy sanitize_docx_package() ngay sau khi đóng Word để loại bỏ customXml, ZOTERO_PREF
  và font CJK fallback còn sót trong .docx.
"""
import argparse
import os
import sys
import time
import win32com.client as win32

# Luôn nạp omml_builder cùng thư mục scripts/ của plugin thay vì hardcode đường dẫn cũ
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from omml_builder import sanitize_docx_package


def export_one(
    docx_path: str,
    pdf_path: str,
    author: str,
    title: str,
    subject: str = "",
    total_minutes: int = 180,
    revision: int = 12,
    sanitize: bool = True,
) -> None:
    """Mở một tệp DOCX qua Word COM, cập nhật toàn bộ trường động và xuất PDF chuẩn."""
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)

    if not os.path.isfile(abs_docx):
        raise FileNotFoundError(f"Không tìm thấy tệp DOCX đầu vào: {abs_docx}")

    pdf_dir = os.path.dirname(abs_pdf)
    if pdf_dir:
        os.makedirs(pdf_dir, exist_ok=True)

    word = None
    doc = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone

        doc = word.Documents.Open(abs_docx, ReadOnly=False)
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
        print(f"[INFO] {os.path.basename(abs_docx)}: {toc_count} TOC, {tof_count} TOF", flush=True)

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
        print(f"[SAVED] {abs_docx}", flush=True)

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

    # Đảm bảo sau khi Word lưu không để lọt customXml, ZOTERO_PREF hay font CJK trong .docx
    if sanitize:
        sanitize_docx_package(
            abs_docx,
            author=author,
            title=title,
            subject=subject,
            total_time_minutes=total_minutes,
            revision=revision,
        )
        print(f"[SANITIZED] {abs_docx}", flush=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Cập nhật trường động và xuất DOCX sang PDF chuẩn qua Microsoft Word COM."
    )
    parser.add_argument("--docx", required=True, help="Đường dẫn tệp .docx đầu vào.")
    parser.add_argument("--pdf", required=True, help="Đường dẫn tệp .pdf đầu ra.")
    parser.add_argument("--author", required=True, help="Tên tác giả / nhóm sinh viên ghi vào metadata.")
    parser.add_argument("--title", required=True, help="Tiêu đề tài liệu ghi vào metadata.")
    parser.add_argument("--subject", default="", help="Mã môn học hoặc chủ đề (tùy chọn).")
    parser.add_argument("--total-minutes", type=int, default=180, help="Tổng thời gian chỉnh sửa (phút) trong app.xml.")
    parser.add_argument("--revision", type=int, default=12, help="Số lần chỉnh sửa trong core.xml.")
    parser.add_argument(
        "--no-sanitize",
        action="store_true",
        help="Bỏ qua bước sanitize_docx_package() sau khi xuất PDF.",
    )
    return parser.parse_args()


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()
    export_one(
        docx_path=args.docx,
        pdf_path=args.pdf,
        author=args.author,
        title=args.title,
        subject=args.subject,
        total_minutes=args.total_minutes,
        revision=args.revision,
        sanitize=not args.no_sanitize,
    )


if __name__ == "__main__":
    main()
