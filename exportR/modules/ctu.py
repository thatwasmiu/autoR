import logging
import os
from pathlib import Path

import win32com.client
from PyPDF2 import PdfReader

logger = logging.getLogger("exportR." + __name__)


def clear_mark_of_the_web(file):
    # Outlook saves attachments with a Zone.Identifier tag. Excel then opens
    # them in Protected View and Workbooks.Open returns None.
    try:
        os.remove(f"{file}:Zone.Identifier")
    except OSError:
        pass


def open_workbook(excel, file):
    clear_mark_of_the_web(file)
    wb = excel.Workbooks.Open(
        str(file),
        UpdateLinks=0,
        ReadOnly=False,
        IgnoreReadOnlyRecommended=True,
    )
    if wb is None:
        count = excel.ProtectedViewWindows.Count
        if count:
            wb = excel.ProtectedViewWindows(count).Edit()
    if wb is None:
        raise RuntimeError(f"Excel did not open '{file.name}'")
    return wb


def hide_dimension_column(sheet):
    # Header is "Dimension （mm)". Matched here because Range.Find also hit
    # cells that only contain the word, such as commodity descriptions.
    used = sheet.UsedRange
    # Value2, not Value: Value turns dates into objects needing win32timezone,
    # which PyInstaller does not bundle.
    values = used.Value2
    if not isinstance(values, tuple):  # single-cell sheet
        values = ((values,),)
    for r, row in enumerate(values):
        for c, value in enumerate(row):
            if isinstance(value, str) and value.strip().lower().startswith("dimension"):
                cell = sheet.Cells(used.Row + r, used.Column + c)
                cell.MergeArea.EntireColumn.Hidden = True
                return


def print_pdf(excel, file):
    output_pdf = file.with_name("CIPL.pdf")

    wb = open_workbook(excel, file)

    all_sheets = [sheet.Name for sheet in wb.Worksheets if sheet.Visible == -1]

    ordered = []
    if "INVForm" in all_sheets:
        ordered.append("INVForm")
    if "PackingList" in all_sheets:
        ordered.append("PackingList")

    for name in all_sheets:
        if name not in ordered:
            ordered.append(name)

    for name in ordered:
        sheet = wb.Worksheets(name)
        hide_dimension_column(sheet)
        sheet.PageSetup.Orientation = 1
        sheet.PageSetup.Zoom = False
        sheet.PageSetup.FitToPagesWide = 1
        sheet.PageSetup.FitToPagesTall = 1

    for i, name in enumerate(ordered):
        wb.Worksheets(name).Move(Before=wb.Worksheets(i + 1))

    wb.Worksheets(ordered).Select()
    wb.ActiveSheet.ExportAsFixedFormat(
        Type=0,
        Filename=str(output_pdf),
        Quality=0,
        IncludeDocProperties=True,
        IgnorePrintAreas=False,
        OpenAfterPublish=False,
    )

    wb.Close(False)
    return output_pdf


def run_ctu_batch(root_folder, status_label=None, row_callback=None):
    root_folder = Path(root_folder)
    files = [
        f for f in root_folder.rglob("*.xls*")
        if "合同_发票_箱单" in f.name and not f.name.startswith("~$")
    ]

    excel = None
    processed = 0
    failed = 0

    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        for idx, file in enumerate(files, 1):
            if status_label:
                status_label.config(text=f"🖨️ In CTU ({idx}/{len(files)}): {file.name}")
                status_label.update_idletasks()
            try:
                output_pdf = print_pdf(excel, file)
                page_count = len(PdfReader(output_pdf).pages)
                processed += 1
                status = f"OK Page: {page_count}"
                logger.info(f"Printed '{file}' -> '{output_pdf}' ({page_count} pages)")
            except Exception as e:
                output_pdf = ""
                failed += 1
                status = f"ERROR: {e}"
                logger.exception(f"Failed to print CTU file: {file}")

            if row_callback:
                row_callback(str(file), str(output_pdf), status)
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                logger.exception("Failed to quit Excel")

    if failed:
        summary = f"⚠️ Done. Printed {processed} file(s), {failed} file(s) lỗi — xem log."
        if status_label:
            status_label.config(text=summary, fg="red")
    else:
        summary = f"✅ Done. Printed {processed} file(s)."
        if status_label:
            status_label.config(text=summary)
    logger.info(summary)
    return summary
