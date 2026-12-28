import io
import logging
import os
import shutil
import tempfile
from pathlib import Path

from PyPDF2 import PdfReader, PdfWriter

from .errors import describe_error
from .files import retry_locked
from .office import office_app
from .signs import DEFAULT_SIGNS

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


def open_workbook(excel, file):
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
    for r, c, value in _filled_cells(sheet.UsedRange):
        if isinstance(value, str) and value.strip().lower().startswith("dimension"):
            sheet.Cells(r, c).MergeArea.EntireColumn.Hidden = True
            return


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


# Hằng số HorizontalAlignment của Excel — các kiểu căn lề còn lại (fill,
# justify, center across selection…) không tràn chữ theo kiểu thường nên bỏ qua.
XL_GENERAL, XL_LEFT, XL_CENTER, XL_RIGHT = 1, -4131, -4108, -4152


class _TextMeasurer:
    """Đo bề rộng (point) cần để hiện đủ 1 dòng chữ, bằng AutoFit trên 1
    workbook nháp — để không đụng vào UsedRange/vùng in của file thật."""

    def __init__(self, excel):
        self.excel = excel
        self.wb = None
        self.widths = {}

    def width(self, text, font):
        # Cùng 1 chữ hay lặp lại nhiều lần trong bảng: chỉ đo 1 lần
        key = text, font.Name, font.Size, font.Bold, font.Italic
        if key not in self.widths:
            self.widths[key] = self._measure(*key)
        return self.widths[key]

    def _measure(self, text, name, size, bold, italic):
        if self.wb is None:
            self.wb = self.excel.Workbooks.Add()
        sheet = self.wb.Worksheets(1)
        cell = sheet.Cells(1, 1)
        cell.NumberFormat = "@"
        # Ô rich text nhiều font thì COM trả về None — giữ font mặc định
        if name:
            cell.Font.Name = name
        if size:
            cell.Font.Size = size
        cell.Font.Bold = bool(bold)
        cell.Font.Italic = bool(italic)
        cell.Value = text
        sheet.Columns(1).AutoFit()
        return sheet.Columns(1).Width

    def close(self):
        if self.wb is not None:
            self.wb.Close(False)
            self.wb = None


def _free_width(sheet, row, col, step, first, last, enough):
    """(bề rộng, cột xa nhất) của các ô trống liền kề mà chữ được tràn sang.

    Chữ không tràn qua ô có dữ liệu, ô gộp, hay ra ngoài vùng in.
    """
    total = 0
    c = col + step
    while first <= c <= last and total < enough:
        neighbor = sheet.Cells(row, c)
        if neighbor.MergeCells or neighbor.Value2 not in (None, ""):
            break
        total += neighbor.Width
        c += step
    return total, c - step


def _surely_fits(text, font_size, width):
    """Ước lượng rộng tay (kể cả chữ Hán ~1em) — chắc chắn vừa thì khỏi đo."""
    return len(text) * font_size * 1.1 + 6 <= width


def _widen_for_cell(sheet, cell, text, measurer, first_col, last_col):
    """Nới cột nếu chữ bị cắt. Trả về (cột trái, cột phải) mà chữ trải tới."""
    reach = cell.Column, cell.Column
    area = cell.MergeArea
    if area.WrapText or area.ShrinkToFit or cell.EntireRow.Hidden:
        return reach
    align = cell.HorizontalAlignment
    if align not in (XL_GENERAL, XL_LEFT, XL_CENTER, XL_RIGHT):
        return reach

    own = area.Width
    font = cell.Font
    if _surely_fits(text, font.Size or 11, own):
        return reach
    needed = measurer.width(text, font)
    if needed <= own:
        return reach

    extra = needed - own
    if cell.MergeCells:
        deficit = extra
    else:
        row, col = cell.Row, cell.Column
        if align == XL_CENTER:
            left, lo = _free_width(sheet, row, col, -1, first_col, last_col, extra / 2)
            right, hi = _free_width(sheet, row, col, 1, first_col, last_col, extra / 2)
            deficit = extra - 2 * min(left, right)
        elif align == XL_RIGHT:
            free, lo = _free_width(sheet, row, col, -1, first_col, last_col, extra)
            hi, deficit = col, extra - free
        else:
            free, hi = _free_width(sheet, row, col, 1, first_col, last_col, extra)
            lo, deficit = col, extra - free
        reach = lo, hi
    if deficit <= 0:
        return reach

    # Nới cột cuối (đang hiện) của vùng — ColumnWidth tính theo ký tự còn
    # Width theo point, quy đổi theo tỉ lệ của chính cột đó.
    columns = area.Columns
    for i in range(columns.Count, 0, -1):
        column = columns(i).EntireColumn
        if column.Width > 0:
            ratio = column.ColumnWidth / column.Width
            # +1pt bù sai số làm tròn theo pixel
            column.ColumnWidth = min(255, column.ColumnWidth + (deficit + 1) * ratio)
            logger.info(f"Widened '{sheet.Name}' column {column.Column} "
                        f"for {cell.Address} by {deficit:.1f}pt")
            break
    return reach


def _widen_clipped_text(sheet, measurer, box, first_col, last_col):
    """Nới cột vừa đủ để chữ 1 dòng không bị cắt (ô gộp hẹp, hay ô bên cạnh
    có dữ liệu chặn chữ tràn). Trả về box mở rộng cho đủ phần chữ tràn ra ngoài."""
    # Mỗi lần hỏi Excel về 1 ô rất chậm: hỏi cỡ chữ theo dòng và bề rộng theo
    # cột, chỉ xét kỹ những ô có thể bị cắt. Cột chỉ nới ra nên số cũ vẫn an toàn.
    top, left, bottom, right = box
    # Dòng/cột mà mọi ô đều tự xuống dòng (WrapText) thì chữ không bao giờ bị cắt ngang.
    wrapped_cols = {c for c in range(left, right + 1)
                    if _range(sheet, (top, c, bottom, c)).WrapText is True}
    rows = {r: _range(sheet, (r, left, r, right)) for r in range(top, bottom + 1)}
    wrapped_rows = {r for r, row in rows.items() if row.WrapText is True}
    font_sizes = {r: row.Font.Size for r, row in rows.items() if r not in wrapped_rows}
    widths = {c: sheet.Columns(c).Width for c in range(left, right + 1)}
    for r, c, value in list(_filled_cells(_range(sheet, box))):
        if (isinstance(value, str) and "\n" not in value
                and c not in wrapped_cols and r not in wrapped_rows):
            # Size là None khi dòng có nhiều cỡ chữ
            if font_sizes[r] and _surely_fits(value, font_sizes[r], widths[c]):
                continue
            left, right = _widen_for_cell(sheet, sheet.Cells(r, c), value, measurer,
                                          first_col, last_col)
            box = _union(box, (r, left, r, right))
    return box


def _grow_clipped_rows(sheet, box):
    """Tăng chiều cao dòng nếu chữ tự xuống dòng bị che bớt. Không bao giờ làm dòng thấp đi.
    (Excel không tính được chiều cao cho ô gộp nên ô gộp giữ nguyên.)"""
    _, left, _, right = box
    for r in sorted({r for r, _, value in _filled_cells(_range(sheet, box)) if isinstance(value, str)}):
        if _range(sheet, (r, left, r, right)).WrapText is False:
            continue
        row = sheet.Rows(r)
        height = row.RowHeight
        if not height:  # dòng đang ẩn
            continue
        row.AutoFit()
        if row.RowHeight < height:
            row.RowHeight = height


# Ảnh rộng hơn mức này so với bảng là ảnh chụp màn hình dán nhầm: ảnh thật đo
# được khoảng 70%, con dấu chỉ khoảng 8%.
PASTED_IMAGE_RATIO = 0.4
# Và phải rộng hơn 9cm: sheet chỉ có 1 cột hẹp thì con dấu cũng vượt tỉ lệ trên.
PASTED_IMAGE_MIN_WIDTH = 255  # point
MSO_COMMENT, MSO_GROUP, MSO_LINKED_PICTURE, MSO_PICTURE, MSO_GRAPHIC = 4, 6, 11, 13, 28

# Cảnh báo sheet in ra ít ảnh hơn số công ty phải ký. main.py tô nền dòng có chữ này.
NO_PICTURE = "Thiếu chữ ký số"
SIGN_ADDED = "Đã tự thêm chữ ký"  # cũng được tô nền: người dùng phải xem lại
POINTS_PER_CM = 72 / 2.54


def _range(sheet, box):
    top, left, bottom, right = box
    return sheet.Range(sheet.Cells(top, left), sheet.Cells(bottom, right))


def _filled_cells(area):
    """(dòng, cột, giá trị) của các ô có nội dung, bỏ qua ô chỉ có dấu cách."""
    values = area.Value2  # not Value: dates would need win32timezone
    if not isinstance(values, tuple):  # single cell
        values = ((values,),)
    top, left = area.Row, area.Column
    for r, row in enumerate(values):
        for c, value in enumerate(row):
            if value is not None and str(value).strip():
                yield top + r, left + c, value


def _box_of(area):
    return (area.Row, area.Column,
            area.Row + area.Rows.Count - 1, area.Column + area.Columns.Count - 1)


def _union(a, b):
    return min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])


def _content_box(sheet, area):
    """Khung nhỏ nhất chứa mọi ô có nội dung (kể cả ô gộp). None nếu trống."""
    last_col = area.Column + area.Columns.Count - 1
    merged_rows = {}  # hỏi Excel theo dòng, vì hỏi từng ô rất chậm
    box = None
    for r, c, _ in _filled_cells(area):
        cell_box = (r, c, r, c)
        if r not in merged_rows:
            # None: dòng có cả ô gộp lẫn ô thường
            row = _range(sheet, (r, area.Column, r, last_col))
            merged_rows[r] = row.MergeCells is not False
        if merged_rows[r]:
            cell_box = _box_of(sheet.Cells(r, c).MergeArea)
        box = _union(box, cell_box) if box else cell_box
    return box


def _remove_pasted_images(sheet, table_width):
    """Xoá ảnh chụp màn hình dán nhầm, giữ con dấu/chữ ký. Trả về số ảnh đã xoá."""
    limit = max(table_width * PASTED_IMAGE_RATIO, PASTED_IMAGE_MIN_WIDTH)
    pasted = [
        shape for shape in sheet.Shapes
        if shape.Type in (MSO_PICTURE, MSO_LINKED_PICTURE)
        and shape.Width > limit
    ]
    for shape in pasted:
        logger.info(f"Removed pasted image '{shape.Name}' on sheet '{sheet.Name}'")
        shape.Delete()
    return len(pasted)


def _tidy_sheet(sheet, measurer):
    """Bỏ ảnh dán nhầm, nới cột, rồi thu vùng in sát nội dung để chữ in ra to hơn.
    Trả về số ảnh đã bỏ."""
    preset = sheet.PageSetup.PrintArea  # vùng in người làm file đã đặt sẵn
    area = sheet.Range(preset) if preset else sheet.UsedRange
    if area.Areas.Count > 1:
        return 0
    box = _content_box(sheet, area)
    if box is None:
        return 0

    removed = _remove_pasted_images(sheet, _range(sheet, box).Width)
    try:
        shapes = [s for s in sheet.Shapes if s.Visible and s.Type != MSO_COMMENT]
        for shape in shapes:
            shape.Placement = 2  # xlMove: nới cột không làm méo con dấu
        # Chữ được tràn tự do, trừ khi vùng in đã đặt sẵn sẽ cắt nó
        limit = _box_of(area) if preset else (1, 1, sheet.Rows.Count, sheet.Columns.Count)
        box = _widen_clipped_text(sheet, measurer, box, limit[1], limit[3])
        _grow_clipped_rows(sheet, box)  # sau khi nới cột: cột rộng hơn thì cần ít dòng hơn
        for shape in shapes:
            start, end = shape.TopLeftCell, shape.BottomRightCell
            box = _union(box, (start.Row, start.Column, end.Row, end.Column))
        box = (max(box[0], limit[0]), max(box[1], limit[1]),
               min(box[2], limit[2]), min(box[3], limit[3]))
        sheet.PageSetup.PrintArea = _range(sheet, box).Address
    except Exception:
        # Chỉ là làm đẹp — hỏng thì vẫn in như cũ
        logger.exception(f"Could not tidy sheet '{sheet.Name}'")
    return removed


def _count_pictures(shape):
    if shape.Type == MSO_GROUP:
        return sum(_count_pictures(item) for item in shape.GroupItems)
    return int(shape.Type in (MSO_PICTURE, MSO_LINKED_PICTURE, MSO_GRAPHIC))


def _printed_pictures(sheet):
    """[(ảnh, số ảnh trong đó)] nằm trong vùng in. Gọi sau _tidy_sheet: ảnh chụp màn
    hình đã bỏ không tính là chữ ký."""
    area = sheet.PageSetup.PrintArea
    found = []
    for shape in sheet.Shapes:
        count = _count_pictures(shape) if shape.Visible else 0
        if count and (not area or sheet.Application.Intersect(
                sheet.Range(shape.TopLeftCell, shape.BottomRightCell), sheet.Range(area)) is not None):
            found.append((shape, count))
    return found


def _count_signatures(sheet, signs):
    """(số ảnh đang có, số ảnh cần có): mỗi công ty có tên ở chỗ ký cần 1 ảnh, và sheet
    có nội dung thì luôn cần ít nhất 1 ảnh.

    Chỗ ký là tên có ô ngay dưới còn trống. Tên ở phần Seller/Buyer đầu trang thì ngay
    dưới là địa chỉ: người mua có tên trên invoice nhưng không ký.
    """
    try:
        cells = {(r, c): _plain(value) for r, c, value in _filled_cells(sheet.UsedRange)}
        if not cells:
            return 0, 0

        def must_sign(company):
            for (r, c), text in cells.items():
                if company in text:
                    _, left, bottom, right = _box_of(sheet.Cells(r, c).MergeArea)
                    if not any((bottom + 1, col) in cells for col in range(left, right + 1)):
                        return True
            return False

        needed = sum(must_sign(_plain(sign["text"])) for sign in signs)
        return sum(count for _, count in _printed_pictures(sheet)), max(1, needed)
    except Exception:
        logger.exception(f"Could not look for signatures on sheet '{sheet.Name}'")
        return 0, 1  # không kiểm tra được thì để người dùng tự xem lại


def _plain(text):
    """Chỉ giữ chữ và số: "VIET NAM", "Vietnam" và "PTE. LTD." viết kiểu nào cũng khớp."""
    return "".join(ch for ch in str(text).casefold() if ch.isalnum())


def _overlaps(a, b):
    """a, b: (trái, trên, phải, dưới)"""
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def _add_signs(sheet, signs, limit):
    """Đặt từng ảnh ngay dưới dòng chữ của nó, tối đa limit ảnh. Trả về số ảnh đã thêm.

    Tên công ty thường có ở cả đầu trang lẫn chỗ ký, nên lấy chỗ thấp nhất mà bên
    dưới còn trống: ở đầu trang thì ngay dưới tên là địa chỉ. Chỗ đó đã có ảnh sẵn
    trong file nghĩa là công ty này đã ký.
    """
    cells = sorted(_filled_cells(sheet.UsedRange), reverse=True, key=lambda cell: cell[0])
    count_filled = sheet.Application.WorksheetFunction.CountA
    signed = [(s.Left, s.Top, s.Left + s.Width, s.Top + s.Height) for s, _ in _printed_pictures(sheet)]
    added = 0
    for sign in signs:
        if added == limit:
            break
        if not (sign["image"] and os.path.isfile(sign["image"])):
            continue
        wanted = _plain(sign["text"])
        for r, c, value in cells:
            if wanted not in _plain(value):
                continue
            cell = sheet.Cells(r, c)
            name = cell.MergeArea
            shape = sheet.Shapes.AddPicture(sign["image"], False, True, 0, 0, -1, -1)
            shape.LockAspectRatio = True
            shape.Width = sign["width"] * POINTS_PER_CM
            left = name.Left
            if cell.HorizontalAlignment == XL_CENTER:
                left += (name.Width - shape.Width) / 2
            shape.Left, shape.Top = max(0, left), name.Top + name.Height + 1
            spot = shape.Left, name.Top, shape.Left + shape.Width, shape.Top + shape.Height
            if any(_overlaps(spot, picture) for picture in signed):
                shape.Delete()
                break
            # Không dùng TopLeftCell: khi sheet có zoom, Excel làm tròn và báo cả dòng
            # tên công ty lẫn cột bên trái, tưởng như ảnh đè lên chữ
            first = c if shape.Left >= name.Left else shape.TopLeftCell.Column
            corner = shape.BottomRightCell
            covered = _range(sheet, (r + name.Rows.Count, first, corner.Row, corner.Column))
            if count_filled(covered):
                shape.Delete()
                continue
            preset = sheet.PageSetup.PrintArea
            if preset and sheet.Range(preset).Areas.Count == 1:
                box = _union(_box_of(sheet.Range(preset)), _box_of(covered))
                sheet.PageSetup.PrintArea = _range(sheet, box).Address
            logger.info(f"Added a signature below {cell.Address} on sheet '{sheet.Name}'")
            added += 1
            break
    return added


def _fit_one_page(sheet):
    excel = sheet.Application
    setup = sheet.PageSetup
    margin = 28  # point, ~1cm
    settings = {"Orientation": 1, "Zoom": False, "FitToPagesWide": 1, "FitToPagesTall": 1,
                "CenterHorizontally": True, "LeftMargin": margin, "RightMargin": margin}
    if not any((setup.LeftHeader, setup.CenterHeader, setup.RightHeader)):
        settings["TopMargin"] = margin
    if not any((setup.LeftFooter, setup.CenterFooter, setup.RightFooter)):
        settings["BottomMargin"] = margin

    def apply():
        for name, value in settings.items():
            setattr(setup, name, value)

    # Mỗi thuộc tính là 1 lần Excel hỏi máy in: gom lại gửi 1 lần nhanh hơn ~4 lần
    try:
        excel.PrintCommunication = False
        try:
            apply()
        finally:
            excel.PrintCommunication = True
    except Exception:  # vd máy không có máy in
        logger.exception(f"Could not batch the page setup of sheet '{sheet.Name}'")
        apply()


def _shows_page_number(sheet):
    """Đầu/chân trang có số trang: "3 of 3" trong bản In Full phải là "1 of 1" khi in riêng."""
    setup = sheet.PageSetup
    if setup.DifferentFirstPageHeaderFooter or setup.OddAndEvenPagesHeaderFooter:
        return True
    texts = (setup.LeftHeader, setup.CenterHeader, setup.RightHeader,
             setup.LeftFooter, setup.CenterFooter, setup.RightFooter)
    return any(code in text.upper() for text in texts for code in ("&P", "&N"))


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


def _export(wb, names, output_pdf, measurer, tidied, signs):
    """tidied: {tên sheet: (số ảnh đã bỏ, (số ảnh có, số ảnh cần), số chữ ký đã thêm)}, dùng chung giữa các cấu hình."""
    for name in names:
        sheet = wb.Worksheets(name)
        # Sheet đã dọn ở cấu hình trước (vd In Full) thì khỏi làm lại
        if name not in tidied:
            hide_dimension_column(sheet)
            removed = _tidy_sheet(sheet, measurer)
            (have, need), added = _count_signatures(sheet, signs), 0
            if have < need:
                try:
                    added = _add_signs(sheet, signs, need - have)
                except Exception:
                    logger.exception(f"Could not add signatures to sheet '{sheet.Name}'")
                have, need = _count_signatures(sheet, signs)
            tidied[name] = removed, (have, need), added
            _fit_one_page(sheet)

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


def print_workbook(excel, file, jobs, signs=()):
    """In 1 file Excel ra nhiều PDF.

    Workbook chỉ mở đúng 1 lần cho mọi cấu hình — mở lại từng lần vừa chậm vừa
    dễ vướng dialog của Excel.

    jobs: [(cấu hình, đường dẫn PDF)].
    Trả về [(cấu hình, đường dẫn PDF, lỗi hoặc None, {sheet: số ảnh đã bỏ}, ["sheet thiếu chữ ký (có/cần)"],
    {sheet: số chữ ký đã thêm})]
    — 1 cấu hình hỏng thì các cấu hình còn lại của file đó vẫn in.
    """
    # Work on a local copy. In a OneDrive folder, Excel AutoSave could write the
    # hidden/widened columns and moved sheets back to the source; syncing can
    # lock files; and long paths break Excel. The copy also drops the Outlook
    # tag that triggers Protected View.
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        local = Path(tmp) / file.name
        retry_locked(shutil.copyfile, file, local)
        return _print_local(excel, local, jobs, signs)


def _print_local(excel, file, jobs, signs):
    wb = open_workbook(excel, file)
    measurer = _TextMeasurer(excel)
    try:
        visible = [sheet.Name for sheet in wb.Worksheets if sheet.Visible == -1]
        lookup = {name.casefold(): name for name in visible}

        results = []
        tidied = {}
        printed = {}  # {tên sheet: trang PDF của nó}
        for config, output_pdf in jobs:
            try:
                names = _job_sheets(config, visible, lookup)
                if not names:
                    raise MissingSheetError(["(workbook không có sheet nào hiện)"])
                local_pdf = file.with_name("export.pdf")
                if all(name in printed for name in names):
                    # Đã có trong PDF trước (vd In Full): lấy lại trang đó, khỏi chờ Excel
                    writer = PdfWriter()
                    for name in names:
                        writer.add_page(printed[name])
                    writer.write(str(local_pdf))
                else:
                    _export(wb, names, local_pdf, measurer, tidied, signs)
                    pages = PdfReader(io.BytesIO(local_pdf.read_bytes())).pages
                    if len(jobs) > 1 and len(pages) == len(names):  # đúng 1 trang/sheet
                        printed.update((name, page) for name, page in zip(names, pages)
                                       if name not in printed
                                       and not _shows_page_number(wb.Worksheets(name)))
                retry_locked(shutil.copyfile, local_pdf, output_pdf)
                removed = {name: tidied[name][0] for name in names if tidied[name][0]}
                unsigned = [f"{name} ({have}/{need})" for name in names
                            for have, need in [tidied[name][1]] if have < need]
                added = {name: tidied[name][2] for name in names if tidied[name][2]}
                results.append((config, output_pdf, None, removed, unsigned, added))
            except Exception as e:
                results.append((config, output_pdf, e, {}, [], {}))
        return results
    finally:
        measurer.close()
        wb.Close(False)


def run_ctu_batch(root_folders, status_label=None, row_callback=None,
                  file_key=DEFAULT_FILE_KEY, print_configs=None, signs=None):
    """signs: [{"text", "image", "width" (cm)}] — mỗi chữ có ở chỗ ký cần 1 ảnh;
    thiếu thì thêm ảnh của nó (nếu đã chọn) và cảnh báo."""
    file_key = (file_key or "").strip()
    if not file_key:
        raise ValueError("Chưa nhập từ khoá tên file cần in")

    configs = normalize_configs(
        DEFAULT_PRINT_CONFIGS if print_configs is None else print_configs)
    if not configs:
        raise ValueError("Chưa cấu hình sheet cần in")

    # Sắp xếp để thứ tự đánh số "(n)" và thứ tự dòng trong bảng luôn như nhau
    # set: a folder and its parent may both be selected
    files = sorted({
        f for root in root_folders for f in Path(root).rglob("*.xls*")
        if file_key in f.name and not f.name.startswith("~$")
    })
    logger.info(f"CTU scan {[str(r) for r in root_folders]} key='{file_key}' configs={configs} "
                f"-> {len(files)} file(s)")

    if not files:
        summary = f"⚠️ Không tìm thấy file nào có '{file_key}' trong tên."
        if status_label:
            status_label.config(text=summary, fg="red")
        logger.info(summary)
        return summary

    outputs = resolve_output_paths(files, configs)

    processed = 0
    failed = 0
    files_to_check = set()  # có ảnh bị bỏ, người dùng cần xem lại
    unsigned_files = set()
    signed_files = set()  # chữ ký do app tự thêm
    signs = [s for s in (DEFAULT_SIGNS if signs is None else signs) if _plain(s["text"])]

    with office_app("Excel.Application") as excel:
        for idx, file in enumerate(files, 1):
            if status_label:
                status_label.config(text=f"🖨️ In CTU ({idx}/{len(files)}): {file.name}")
                status_label.update_idletasks()

            jobs = [(config, outputs[(file, config)]) for config in configs]
            try:
                results = print_workbook(excel, file, jobs, signs)
            except Exception as e:
                # Không mở nổi workbook — mọi cấu hình của file này cùng hỏng
                logger.exception(f"Failed to open CTU file: {file}")
                results = [(config, target, e, {}, [], {}) for config, target in jobs]

            for config, target, error, removed, unsigned, added in results:
                if error is None:
                    try:
                        page_count = len(PdfReader(target).pages)
                    except Exception:
                        page_count = 0
                    processed += 1
                    status = f"OK Page: {page_count}"
                    if removed:
                        files_to_check.add(file)
                        status += (f"\n⚠️ Đã bỏ {sum(removed.values())} ảnh "
                                   f"({', '.join(removed)}) — kiểm tra lại")
                    if added:
                        signed_files.add(file)
                        status += f"\n⚠️ {SIGN_ADDED}: " + ", ".join(
                            f"{name} (+{n})" for name, n in added.items()) + " — kiểm tra lại"
                    if unsigned:
                        unsigned_files.add(file)
                        status += f"\n⚠️ {NO_PICTURE}: {', '.join(unsigned)}"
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

    total = len(files) * len(configs)
    check = f" ⚠️ {len(files_to_check)} file có ảnh bị bỏ, hãy kiểm tra lại." if files_to_check else ""
    if signed_files:
        check += f" ⚠️ {len(signed_files)} file {SIGN_ADDED.lower()}, hãy kiểm tra lại."
    if unsigned_files:
        check += f" ⚠️ {len(unsigned_files)} file có sheet {NO_PICTURE.lower()}."
    if failed:
        summary = (f"⚠️ Done. Xuất {processed}/{total} PDF từ {len(files)} file, "
                   f"{failed} lỗi — xem cột Status.{check}")
        if status_label:
            status_label.config(text=summary, fg="red")
    else:
        summary = f"✅ Done. Xuất {processed} PDF từ {len(files)} file.{check}"
        if status_label:
            status_label.config(text=summary, fg="red" if unsigned_files or signed_files else "blue")
    logger.info(summary)
    return summary
