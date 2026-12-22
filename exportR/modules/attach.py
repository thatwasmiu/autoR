import logging
import os
import shutil
import tempfile
from pathlib import Path

from PyPDF2 import PdfReader, PdfWriter

from .errors import describe_error
from .files import retry_locked
from .office import office_app

logger = logging.getLogger("exportR." + __name__)


class AttachError(Exception):
    """Lỗi đã được diễn giải sẵn để hiển thị thẳng lên UI."""

PDF_EXTS = {".pdf"}
WORD_EXTS = {".doc", ".docx", ".rtf"}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm"}
SUPPORTED_EXTS = PDF_EXTS | WORD_EXTS | EXCEL_EXTS

# filetypes cho tkinter.filedialog.askopenfilenames
FILE_TYPES = [
    ("Tất cả file hỗ trợ", "*.pdf *.doc *.docx *.rtf *.xls *.xlsx *.xlsm"),
    ("PDF", "*.pdf"),
    ("Word", "*.doc *.docx *.rtf"),
    ("Excel", "*.xls *.xlsx *.xlsm"),
]

# Style áp cho file Word/Excel lúc convert sang PDF. File PDF gắn vào giữ nguyên.
DEFAULT_STYLE = {
    "orientation": "keep",  # keep | portrait | landscape
    "paper": "keep",        # keep | a4 | letter
    "fit_width": True,      # chỉ Excel: ép vừa 1 trang theo chiều ngang
}

_WORD_ORIENTATION = {"portrait": 0, "landscape": 1}   # wdOrientPortrait/Landscape
_WORD_PAPER = {"a4": 7, "letter": 2}                  # wdPaperA4/wdPaperLetter
_EXCEL_ORIENTATION = {"portrait": 1, "landscape": 2}  # xlPortrait/xlLandscape
_EXCEL_PAPER = {"a4": 9, "letter": 1}                 # xlPaperA4/xlPaperLetter


def kind_of(path):
    """'PDF' | 'Word' | 'Excel' | None — dùng cho cột Loại ở bảng xem trước."""
    ext = Path(path).suffix.lower()
    if ext in PDF_EXTS:
        return "PDF"
    if ext in WORD_EXTS:
        return "Word"
    if ext in EXCEL_EXTS:
        return "Excel"
    return None


def probe_page_count(path):
    """Số trang của file PDF. Word/Excel trả None vì phải convert mới biết."""
    if kind_of(path) != "PDF":
        return None
    try:
        with open(path, "rb") as fh:
            return len(PdfReader(fh).pages)
    except Exception:
        logger.warning(f"Không đọc được số trang của '{path}'", exc_info=True)
        return None


def _word_to_pdf(src, out_pdf, style):
    with office_app("Word.Application") as word:
        doc = word.Documents.Open(str(src), ReadOnly=True)
        try:
            page_setup = doc.PageSetup
            if style["orientation"] in _WORD_ORIENTATION:
                page_setup.Orientation = _WORD_ORIENTATION[style["orientation"]]
            if style["paper"] in _WORD_PAPER:
                page_setup.PaperSize = _WORD_PAPER[style["paper"]]
            doc.ExportAsFixedFormat(OutputFileName=str(out_pdf), ExportFormat=17)
        finally:
            doc.Close(False)


def _excel_to_pdf(src, out_pdf, style):
    with office_app("Excel.Application") as excel:
        wb = excel.Workbooks.Open(str(src), ReadOnly=True)
        try:
            for sheet in wb.Worksheets:
                if sheet.Visible != -1:
                    continue
                page_setup = sheet.PageSetup
                if style["orientation"] in _EXCEL_ORIENTATION:
                    page_setup.Orientation = _EXCEL_ORIENTATION[style["orientation"]]
                if style["paper"] in _EXCEL_PAPER:
                    page_setup.PaperSize = _EXCEL_PAPER[style["paper"]]
                if style["fit_width"]:
                    page_setup.Zoom = False
                    page_setup.FitToPagesWide = 1
                    page_setup.FitToPagesTall = False
            wb.ExportAsFixedFormat(Type=0, Filename=str(out_pdf), Quality=0,
                                   IncludeDocProperties=True, IgnorePrintAreas=False,
                                   OpenAfterPublish=False)
        finally:
            wb.Close(False)


def convert_to_pdf(src, tmp_dir, style=None):
    """Trả về đường dẫn PDF của `src`. File PDF thì dùng luôn, Word/Excel thì
    convert ra PDF tạm trong `tmp_dir` theo `style`."""
    src = Path(src)
    ext = src.suffix.lower()

    if ext in PDF_EXTS:
        return src

    style = {**DEFAULT_STYLE, **(style or {})}
    if ext not in WORD_EXTS | EXCEL_EXTS:
        raise ValueError(f"Không hỗ trợ định dạng '{ext}' ({src.name})")

    # Mở bản sao: tránh khoá của OneDrive và Protected View của file Outlook
    work_dir = Path(tempfile.mkdtemp(dir=tmp_dir))
    local = work_dir / src.name
    retry_locked(shutil.copyfile, src, local)
    out_pdf = work_dir / "out.pdf"
    if ext in WORD_EXTS:
        _word_to_pdf(local, out_pdf, style)
    else:
        _excel_to_pdf(local, out_pdf, style)

    logger.info(f"Converted '{src}' -> '{out_pdf}' (style={style})")
    return out_pdf


def attach_files_to_pdf(cipl_pdf, attachments, base_pages, style=None):
    """Dựng lại `cipl_pdf` = `base_pages` trang gốc + toàn bộ trang của `attachments`.

    Ghi đè trực tiếp lên `cipl_pdf`. Vì luôn dựng từ `base_pages` trang đầu nên gọi
    lại nhiều lần sẽ *thay thế* phần đính kèm cũ chứ không cộng dồn.

    Trả về tổng số trang sau khi gộp.
    """
    cipl_pdf = Path(cipl_pdf)
    attachments = [Path(a) for a in attachments]

    if not cipl_pdf.exists():
        raise AttachError(f"Không tìm thấy {cipl_pdf.name}")

    tmp_dir = Path(tempfile.mkdtemp(prefix="exportR_attach_"))
    tmp_pdf = cipl_pdf.with_name(cipl_pdf.name + ".tmp")
    open_streams = []

    try:
        writer = PdfWriter()

        base_stream = open(cipl_pdf, "rb")
        open_streams.append(base_stream)
        base_reader = PdfReader(base_stream)
        for page in base_reader.pages[:base_pages]:
            writer.add_page(page)

        for src in attachments:
            try:
                pdf_path = convert_to_pdf(src, tmp_dir, style)
            except Exception as e:
                raise AttachError(f"{Path(src).name}: {describe_error(e, src)}") from e
            stream = open(pdf_path, "rb")
            open_streams.append(stream)
            for page in PdfReader(stream).pages:
                writer.add_page(page)

        total_pages = len(writer.pages)
        with open(tmp_pdf, "wb") as out:
            writer.write(out)

        # Đóng stream đọc CIPL trước khi ghi đè, nếu không Windows sẽ chặn
        for stream in open_streams:
            stream.close()
        open_streams.clear()

        retry_locked(os.replace, tmp_pdf, cipl_pdf)
    except AttachError:
        logger.exception(f"Failed to attach files to {cipl_pdf}")
        raise
    except Exception as e:
        logger.exception(f"Failed to attach files to {cipl_pdf}")
        raise AttachError(describe_error(e, cipl_pdf)) from e
    finally:
        for stream in open_streams:
            stream.close()
        shutil.rmtree(tmp_dir, ignore_errors=True)
        # Dọn file .tmp còn sót khi os.replace thất bại (CIPL.pdf đang mở)
        if tmp_pdf.exists():
            try:
                tmp_pdf.unlink()
            except OSError:
                logger.warning(f"Không xoá được file tạm '{tmp_pdf}'")

    logger.info(
        f"Attached {len(attachments)} file(s) to '{cipl_pdf}' "
        f"({base_pages} -> {total_pages} pages)"
    )
    return total_pages
