import logging
from pathlib import Path

import win32com.client
from PyPDF2 import PdfReader

from .errors import describe_error

logger = logging.getLogger("exportR." + __name__)

# Từ khoá mặc định trong tên file cần in. Người dùng sửa được ở màn hình CTU.
DEFAULT_FILE_KEY = "合同_发票_箱单"

# Nhãn của cấu hình "in toàn bộ workbook" — mọi cấu hình khác là tên sheet.
FULL = "In Full"

# Mỗi phần tử là 1 cấu hình = 1 file PDF. Nhiều sheet trong cùng 1 cấu hình thì
# cách nhau dấu phẩy ("INVForm, PackingList") và gộp chung vào 1 PDF.
DEFAULT_PRINT_CONFIGS = [FULL, "PackingList", "INVForm", "SHIPPING AGREEMENT"]

# In Full luôn được in nên UI hiện nó thành dòng cố định, không xoá được —
# đây là phần còn lại mà người dùng thêm/bớt được.
DEFAULT_SHEET_CONFIGS = [c for c in DEFAULT_PRINT_CONFIGS if c != FULL]

# Ký tự Windows không cho đặt trong tên file — tên sheet thì lại cho phép
INVALID_NAME_CHARS = '\\/:*?"<>|'

# Thứ tự ưu tiên khi in toàn bộ workbook (so khớp không phân biệt hoa thường)
FULL_SHEET_ORDER = ("invform", "packinglist")


class MissingSheetError(Exception):
    """Workbook không có (hoặc đang ẩn) sheet mà cấu hình yêu cầu."""

    def __init__(self, names):
        self.names = list(names)
        super().__init__("Không có sheet " + ", ".join(self.names))


def parse_config(config):
    """Tên các sheet của 1 cấu hình. Trả về [] nghĩa là in toàn bộ workbook."""
    text = (config or "").strip()
    if not text or text.casefold() == FULL.casefold():
        return []
    return [part.strip() for part in text.split(",") if part.strip()]


def normalize_configs(configs):
    """Bỏ dòng trống và dòng trùng, giữ nguyên thứ tự người dùng xếp."""
    seen = set()
    result = []
    for config in configs or []:
        text = (config or "").strip()
        key = text.casefold()
        if not text or key in seen:
            continue
        seen.add(key)
        result.append(FULL if key == FULL.casefold() else text)
    return result


def parse_saved_configs(value):
    """Đọc cấu hình in đã lưu -> [(tên, có bật không)]. None nghĩa là chưa lưu.

    Chấp nhận cả bản lưu cũ (list chuỗi, coi như bật hết) lẫn bản mới
    (list {"name", "on"}) để người dùng nâng cấp app không mất cấu hình.
    """
    if not isinstance(value, list):
        return None
    entries = []
    for item in value:
        if isinstance(item, str):
            name, enabled = item.strip(), True
        elif isinstance(item, dict):
            name, enabled = str(item.get("name", "")).strip(), bool(item.get("on", True))
        else:
            continue
        if name:
            entries.append((name, enabled))
    return entries


def sanitize_filename(name):
    cleaned = "".join("_" if ch in INVALID_NAME_CHARS else ch for ch in name)
    # Windows cắt bỏ dấu cách/dấu chấm ở cuối tên file
    return cleaned.strip(" .") or "Sheet"


def config_base_name(config):
    """Tên file (chưa có .pdf) mà 1 cấu hình xuất ra."""
    sheets = parse_config(config)
    return "CIPL" if not sheets else sanitize_filename(sheets[0])


def unique_path(folder, stem, claimed):
    """Đường dẫn PDF chưa có trên đĩa và chưa bị cấu hình khác chiếm lần chạy này."""
    candidate = folder / f"{stem}.pdf"
    index = 0
    while candidate.exists() or candidate in claimed:
        index += 1
        candidate = folder / f"{stem} ({index}).pdf"
    claimed.add(candidate)
    return candidate


def resolve_output_paths(files, configs):
    """{(file, cấu hình): đường dẫn PDF}.

    Không bao giờ ghi đè: tên đã có sẵn trên đĩa, hoặc đã cấp cho file Excel
    khác trong cùng thư mục ở lần chạy này, thì đánh số "(1)", "(2)"…
    """
    claimed = set()
    outputs = {}
    for file in files:
        for config in configs:
            outputs[(file, config)] = unique_path(
                file.parent, config_base_name(config), claimed)
    return outputs


def _fit_one_page(sheet):
    sheet.PageSetup.Orientation = 1
    sheet.PageSetup.Zoom = False
    sheet.PageSetup.FitToPagesWide = 1
    sheet.PageSetup.FitToPagesTall = 1


def _job_sheets(config, visible, lookup):
    """Các sheet của 1 cấu hình, theo đúng thứ tự sẽ in."""
    wanted = parse_config(config)
    if not wanted:
        ordered = []
        for key in FULL_SHEET_ORDER:
            if key in lookup:
                ordered.append(lookup[key])
        ordered += [name for name in visible if name not in ordered]
        return ordered

    missing = [name for name in wanted if name.casefold() not in lookup]
    if missing:
        raise MissingSheetError(missing)
    return [lookup[name.casefold()] for name in wanted]


def _export(wb, names, output_pdf):
    for name in names:
        _fit_one_page(wb.Worksheets(name))

    # ExportAsFixedFormat xuất theo thứ tự sheet trong workbook chứ không theo
    # thứ tự chọn, nên phải dời sheet lên đầu trước khi Select.
    for i, name in enumerate(names):
        wb.Worksheets(name).Move(Before=wb.Worksheets(i + 1))

    wb.Worksheets(names).Select()
    wb.ActiveSheet.ExportAsFixedFormat(
        Type=0,
        Filename=str(output_pdf),
        Quality=0,
        IncludeDocProperties=True,
        IgnorePrintAreas=False,
        OpenAfterPublish=False,
    )


def print_workbook(excel, file, jobs):
    """In 1 file Excel ra nhiều PDF.

    Workbook chỉ mở đúng 1 lần cho mọi cấu hình — mở lại từng lần vừa chậm vừa
    dễ vướng dialog của Excel.

    jobs: [(cấu hình, đường dẫn PDF)].
    Trả về [(cấu hình, đường dẫn PDF, lỗi hoặc None)] — 1 cấu hình hỏng thì các
    cấu hình còn lại của file đó vẫn in.
    """
    wb = excel.Workbooks.Open(str(file))
    try:
        visible = [sheet.Name for sheet in wb.Worksheets if sheet.Visible == -1]
        lookup = {name.casefold(): name for name in visible}

        results = []
        for config, output_pdf in jobs:
            try:
                names = _job_sheets(config, visible, lookup)
                if not names:
                    raise MissingSheetError(["(workbook không có sheet nào hiện)"])
                _export(wb, names, output_pdf)
                results.append((config, output_pdf, None))
            except Exception as e:
                results.append((config, output_pdf, e))
        return results
    finally:
        wb.Close(False)


def run_ctu_batch(root_folder, status_label=None, row_callback=None,
                  file_key=DEFAULT_FILE_KEY, print_configs=None):
    root_folder = Path(root_folder)
    file_key = (file_key or "").strip()
    if not file_key:
        raise ValueError("Chưa nhập từ khoá tên file cần in")

    configs = normalize_configs(
        DEFAULT_PRINT_CONFIGS if print_configs is None else print_configs)
    if not configs:
        raise ValueError("Chưa cấu hình sheet cần in")

    # Sắp xếp để thứ tự đánh số "(n)" và thứ tự dòng trong bảng luôn như nhau
    files = sorted(
        f for f in root_folder.rglob("*.xls*")
        if file_key in f.name and not f.name.startswith("~$")
    )
    logger.info(f"CTU scan '{root_folder}' key='{file_key}' configs={configs} "
                f"-> {len(files)} file(s)")

    if not files:
        summary = f"⚠️ Không tìm thấy file nào có '{file_key}' trong tên."
        if status_label:
            status_label.config(text=summary, fg="red")
        logger.info(summary)
        return summary

    outputs = resolve_output_paths(files, configs)

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    processed = 0
    failed = 0

    try:
        for idx, file in enumerate(files, 1):
            if status_label:
                status_label.config(text=f"🖨️ In CTU ({idx}/{len(files)}): {file.name}")
                status_label.update_idletasks()

            jobs = [(config, outputs[(file, config)]) for config in configs]
            try:
                results = print_workbook(excel, file, jobs)
            except Exception as e:
                # Không mở nổi workbook — mọi cấu hình của file này cùng hỏng
                logger.exception(f"Failed to open CTU file: {file}")
                results = [(config, target, e) for config, target in jobs]

            for config, target, error in results:
                if error is None:
                    try:
                        page_count = len(PdfReader(target).pages)
                    except Exception:
                        page_count = 0
                    processed += 1
                    status = f"OK Page: {page_count}"
                    output_pdf = str(target)
                    logger.info(f"Printed '{file}' [{config}] -> '{target}' "
                                f"({page_count} pages)")
                else:
                    page_count = 0
                    output_pdf = ""
                    failed += 1
                    # File PDF cũ đang mở là nguyên nhân hay gặp nhất
                    status = f"❌ {describe_error(error, target)}"
                    logger.error(f"Failed to print '{file}' [{config}]: {error}")

                if row_callback:
                    row_callback(str(file), output_pdf, status, page_count, config)
    finally:
        excel.Quit()

    total = len(files) * len(configs)
    if failed:
        summary = (f"⚠️ Done. Xuất {processed}/{total} PDF từ {len(files)} file, "
                   f"{failed} lỗi — xem log.")
        if status_label:
            status_label.config(text=summary, fg="red")
    else:
        summary = f"✅ Done. Xuất {processed} PDF từ {len(files)} file."
        if status_label:
            status_label.config(text=summary)
    logger.info(summary)
    return summary
