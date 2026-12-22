import io
import logging
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from modules import find_excel_files, load_active_hs_codes, normalize_code
from modules.files import retry_locked

logger = logging.getLogger("exportR." + __name__)

HIGHLIGHT_FILL = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")


def highlight_cargoes_file(file_path, hs_codes):
    wb = load_workbook(file_path)
    highlighted = 0
    changed = False

    for ws in wb.worksheets:
        for row in ws.iter_rows(min_col=5, max_col=5):
            cell = row[0]
            if cell.value is None:
                continue
            if normalize_code(cell.value) in hs_codes:
                highlighted += 1
                if cell.fill.fgColor.rgb != HIGHLIGHT_FILL.fgColor.rgb:
                    cell.fill = HIGHLIGHT_FILL
                    changed = True

    if changed:  # already highlighted: leave the file alone, so OneDrive has nothing to upload
        # Build in memory first: a failed wb.save(path) leaves a broken file behind
        buffer = io.BytesIO()
        wb.save(buffer)
        retry_locked(Path(file_path).write_bytes, buffer.getvalue())

    return highlighted


def run_hs_check(root_folders, status_label=None, row_callback=None):
    hs_codes = load_active_hs_codes()
    # dict.fromkeys: a folder and its parent may both be selected
    files = list(dict.fromkeys(
        f for root in root_folders
        for f in find_excel_files(str(root), pattern=r"^CARGOES_LIST")
    ))

    processed = 0
    failed = 0
    errors = []
    total_highlighted = 0

    for f in files:
        if status_label:
            status_label.config(text=f"📄 Checking: {f}")
            status_label.update_idletasks()
        try:
            highlighted = highlight_cargoes_file(f, hs_codes)
            total_highlighted += highlighted
            processed += 1
            logger.info(f"Checked '{f}': highlighted {highlighted} cell(s)")
            if highlighted and row_callback:
                row_callback(str(f), highlighted)
        except Exception as e:
            failed += 1
            logger.exception(f"Failed to process file: {f}")
            if row_callback:
                row_callback(str(f), "❌ Lỗi")
            errors.append(str(e))

    if failed:
        summary = (
            f"⚠️ Done. Checked {processed} file(s), highlighted {total_highlighted} cell(s), "
            f"{failed} file(s) lỗi: {errors[0]}"
        )
        if status_label:
            status_label.config(text=summary, fg="red")
    else:
        summary = f"✅ Done. Checked {processed} file(s), highlighted {total_highlighted} cell(s)."
        if status_label:
            status_label.config(text=summary)
    logger.info(summary)
