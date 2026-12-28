import re
import sys
import os
import random
from pathlib import Path
from datetime import datetime, timedelta, time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog, font as tkfont
from tkcalendar import DateEntry
import threading
from collections import defaultdict

from modules import (
    write_daily_report,
    run_ctu_batch,
    DEFAULT_FILE_KEY,
    DEFAULT_PRINT_CONFIGS,
    DEFAULT_SHEET_CONFIGS,
    FULL,
    normalize_configs,
    parse_saved_configs,
    get_secret,
    get_setting,
    set_secret,
    set_setting,
    attach_files_to_pdf,
    AttachError,
    describe_error,
    probe_page_count,
    kind_of,
    DEFAULT_STYLE,
    FILE_TYPES,
    describe_hs_codes,
    list_active_hs_codes,
    get_sheet_url,
    set_sheet_url,
    sync_hs_codes_from_sheet,
    reset_hs_codes,
)
from daily_invoice import get_data
# from weekly_report import create_weekly_report
from hs_code_check import run_hs_check
from modules import signs as sign_images
from modules.ctu import NO_PICTURE, SIGN_ADDED
from modules.folder_dialog import pick_folders
from modules.so_dinh_danh import KINDS, TARGETS, run_batch as issue_numbers
from log_config import setup_logging
from version import APP_NAME, VERSION
import updater

logger = setup_logging()
ignore_folders = {"xml", "__pycache__"}

ROUTE_LABELS = {'1': "Xanh", '2': "Vàng", '3': "Đỏ"}


def format_route_type(route_code, date_str):
    label = ROUTE_LABELS.get(route_code, route_code or "")
    try:
        date_val = datetime.strptime(date_str, "%d/%m/%Y %H:%M:%S")
    except (ValueError, TypeError):
        return label
    if route_code in ("1", "2") and date_val.time() > time(17, 0):
        label = f"{label} OT"
    return label


FLAME_TIPS = [" ( ", "  )", " ) ", "(  "]
CANDLES = 5
CAKE_WIDTH = CANDLES * 5


TULIP = [
    r" _  _ ",
    r"( \/ )",
    r" \  / ",
    r"  \/  ",
    r"  ||  ",
    r"\ || /",
    r" \||/ ",
]
TULIP_PETAL_ROWS = 4
TULIP_COLORS = ["#e03131", "#f06595", "#f59f00", "#ae3ec9"]

# ✨ Lấp lánh: mỗi đốm sáng dần rồi tắt dần theo vòng, lệch pha nhau
SPARKLE_CYCLE = [" ", " ", " ", "·", "✧", "✦", "✧", "·", " "]
# Nền app là #f0f0f0 nên trắng/vàng nhạt sẽ tàng hình — dùng dải vàng cam đậm
SPARKLE_COLORS = ["#f59f00", "#e67700", "#e8590c", "#f06595"]
SPARKLE_SKY_ROWS = 2      # dải trời phía trên bánh để đốm sáng bay
SPARKLE_MARGIN = 7        # lề trống hai bên, cũng để đốm sáng bay
SPARKLE_COUNT = 34
SPARKLE_SEED = 20260921

_sparkle_cache = {}


def sparkle_spots(free_cells, key):
    """Bốc vị trí đốm sáng NGAY TRONG các ô nền trống, không bốc rồi loại —
    bốc rồi loại thì phần lớn đốm rơi vào nét vẽ và bị bỏ, hình gần như không lấp lánh.
    Bố cục nền không đổi giữa các khung nên chỉ tính 1 lần cho mỗi khổ hình."""
    if key not in _sparkle_cache:
        rng = random.Random(SPARKLE_SEED)
        chosen = rng.sample(free_cells, min(SPARKLE_COUNT, len(free_cells)))
        _sparkle_cache[key] = [
            (row, col, rng.randrange(len(SPARKLE_CYCLE)),
             rng.randrange(len(SPARKLE_COLORS)))
            for row, col in chosen
        ]
    return _sparkle_cache[key]


def merge_runs(cells):
    """Gộp các ô liền nhau cùng tag để Text.insert ít lần hơn."""
    runs = []
    for char, tag in cells:
        if runs and runs[-1][1] == tag:
            runs[-1][0] += char
        else:
            runs.append([char, tag])
    return [(text, tag) for text, tag in runs]


def add_sparkles(rows, tick):
    """Rắc đốm sáng vào nền trống quanh hình.

    Chỉ nhận ô mang tag "space" — ô trắng bên trong bánh hay giữa cánh hoa mang
    tag của chính nét vẽ đó, nếu lọc theo ký tự trắng thì đốm sẽ rơi vào giữa hình.
    """
    grid = [[(ch, tag) for text, tag in row for ch in text] for row in rows]
    free_cells = [(r, c)
                  for r, line in enumerate(grid)
                  for c, (_, tag) in enumerate(line)
                  if tag == "space"]
    key = (len(grid), max(len(line) for line in grid))

    for row, col, phase, color in sparkle_spots(free_cells, key):
        glyph = SPARKLE_CYCLE[(tick + phase) % len(SPARKLE_CYCLE)]
        if glyph != " ":
            grid[row][col] = (glyph, f"sparkle{color}")

    return [merge_runs(line) for line in grid]


def cake_frame(tick):
    """1 khung hình: list các dòng, mỗi dòng là list (đoạn chữ, tag).
    Bánh kem ở giữa (lửa nến lay động lệch nhịp), 2 bên là hoa tulip trên bãi cỏ."""
    tips = "".join(" " + FLAME_TIPS[(tick + k * k) % len(FLAME_TIPS)] + " " for k in range(CANDLES))
    cake = [
        (" " + tips, "flame"),
        (" " + " (_) " * CANDLES, "flame"),
        (" " + "  |  " * CANDLES, "candle"),
        (" " + "__|__" * CANDLES, "cake"),
        ("|" + "~" * CAKE_WIDTH + "|", "cake"),
        ("|" + "Sinh Nhật".center(CAKE_WIDTH) + "|", "cake"),
        ("|" + "Vui Vẻ <3 <3".center(CAKE_WIDTH) + "|", "cake"),
        ("|" + "_" * CAKE_WIDTH + "|", "cake"),
    ]

    def tulip(idx, row):
        r = row - (len(cake) - len(TULIP))  # hoa đứng sát đáy, ngang chân bánh
        if r < 0:
            return (" " * len(TULIP[0]), "space")
        return (TULIP[r], f"tulip{idx}" if r < TULIP_PETAL_ROWS else "stem")

    rows = [
        [tulip(0, row), (" ", "space"), tulip(1, row), ("  ", "space"),
         (line.ljust(CAKE_WIDTH + 2), tag),
         ("  ", "space"), tulip(2, row), (" ", "space"), tulip(3, row)]
        for row, (line, tag) in enumerate(cake)
    ]
    margin = (" " * SPARKLE_MARGIN, "space")
    rows = [[margin] + row + [margin] for row in rows]

    width = sum(len(text) for text, _ in rows[0])
    sky = [[(" " * width, "space")] for _ in range(SPARKLE_SKY_ROWS)]
    rows = sky + rows + [[("^" * width, "stem")]]
    return add_sparkles(rows, tick)


def format_date_only(date_str):
    if not date_str:
        return ""
    try:
        return datetime.strptime(date_str, "%d/%m/%Y %H:%M:%S").strftime("%d/%m/%Y")
    except (ValueError, TypeError):
        return date_str

# pyinstaller --clean --onefile --noconsole --name eportR --add-data "resources/daily_template.xlsx;resources" --add-data "resources/logo.ico;resources" --icon=resources/logo.ico main.py

def collect_daily_data(root, status_label=None, problems=None):
    """problems: list nhận tên thư mục/file không đọc được, để báo cho người dùng."""
    if problems is None:
        problems = []
    folders = [
        f for f in root.iterdir()
        if f.is_dir() and f.name.lower() not in ignore_folders
    ]
    folders = sorted(folders, key=folder_sort_key)
    grouped = defaultdict(list)

    for i, folder in enumerate(folders, start=1):
        try:
            if status_label:
                status_label.config(text=f"Đang xử lý ({i}/{len(folders)}): {folder.name}")
                status_label.update_idletasks()
            logger.info(f"Processing folder ({i}/{len(folders)}): {folder.name}")

            data = get_data(folder, problems)
            method = (data.get("method") or "Khác").strip().lower()
            if method in ("air", "sea"):
                method = "air - sea"
            grouped[method].append(data)
            logger.debug(f"Folder '{folder.name}' -> method={method!r}, nvlCode={data.get('nvlCode')!r}, declareCode={data.get('declareCode')!r}")

        except Exception:
            logger.exception(f"Failed to process folder: {folder.name}")
            problems.append(folder.name)

    result = {
        method: sorted(items, key=nvl_code_number)
        for method, items in sorted(grouped.items())
    }
    logger.info("Grouped folders: " + ", ".join(f"{m} x{len(v)}" for m, v in result.items()))
    return result


def nvl_code_number(data):
    nvlCode = data.get("nvlCode") or ""
    match = re.search(r'\d+', nvlCode)
    return int(match.group()) if match else float('inf')


def export_excel(root, grouped, status_label=None):
    """Lưu báo cáo của 1 thư mục ngày vào chính thư mục đó."""
    timestamp = datetime.now().strftime("%H%M%S")
    output_file = root / f"BC_{root.name}_{timestamp}.xlsx"
    template_path = get_resource_path("resources/daily_template.xlsx")
    if status_label:
        status_label.config(text="Đang xuất file Excel…")
        status_label.update_idletasks()
    wb = write_daily_report(template_path, grouped)
    wb.save(output_file)
    if status_label:
        status_label.config(text=f"✅ Đã lưu: {str(output_file)}")
    os.startfile(output_file)



def folder_sort_key(f):
    match = re.match(r"\d+", f.name)
    if match:
        return int(match.group())
    return float('inf')

FOLDER_SEPARATOR = " | "  # "|" không thể có trong tên thư mục Windows


def parse_folders(text):
    parts = (part.strip() for part in text.split(FOLDER_SEPARATOR.strip()))
    return list(dict.fromkeys(Path(part) for part in parts if part))


def choose_folders(root, entry):
    owner = int(root.wm_frame(), 16)

    def show(folders):
        entry.delete(0, tk.END)
        entry.insert(0, FOLDER_SEPARATOR.join(folders))

    # Chạy ở luồng riêng: hộp thoại ngoài Tk trên luồng chính có thể làm crash khi after() chạy
    def task():
        try:
            folders = pick_folders(owner, "Chọn thư mục (giữ Ctrl để chọn nhiều)")
        except Exception as e:
            logger.exception("Failed to open folder dialog")
            message = f"Không mở được hộp thoại chọn thư mục: {e}"
            root.after(0, lambda: messagebox.showerror("Lỗi", message, parent=root))
            return
        if folders:
            root.after(0, show, folders)

    threading.Thread(target=task, daemon=True).start()


def run_app():
    root = tk.Tk()
    root.iconbitmap(get_resource_path("resources/logo.ico"))
    root.title(f"{APP_NAME} v{VERSION} - Daily Report Tool")
    root.geometry("1000x650")

    tk.Label(root, text="Thư mục (chọn được nhiều):").pack(pady=5)

    folder_entry = tk.Entry(root, width=80)
    folder_entry.pack(pady=5)

    tk.Button(root, text="Browse", command=lambda: choose_folders(root, folder_entry)).pack(pady=5)

    # ✅ Report type selection
    report_type = tk.StringVar(value="ctu")

    tk.Label(root, text="Chọn chức năng:").pack(pady=5)

    frame = tk.Frame(root)
    frame.pack()

    # ✅ Get current week range (Mon → Sun)
    today = datetime.today()
    start_of_week = today - timedelta(days=today.weekday())   # Monday
    end_of_week = start_of_week + timedelta(days=6)           # Sunday


    # ✅ Week selector (placed BEFORE Run button)
    week_frame = tk.Frame(root)

    # ✅ HS code source row (shown only for HS Check)
    hs_config_frame = tk.Frame(root)

    # ✅ Cấu hình CTU (chỉ hiện ở mode CTU): từ khoá tên file + danh sách cấu
    # hình in. Mỗi dòng cấu hình xuất ra 1 PDF; nhiều sheet trong cùng 1 dòng
    # thì cách nhau dấu phẩy và gộp chung. "In Full" gộp toàn bộ sheet vào 1
    # file CIPL.pdf, luôn in và không xoá được. Cả hai được lưu cho lần mở sau.
    ctu_config_frame = tk.Frame(root)

    tk.Label(ctu_config_frame, text="Từ khoá tên file:").grid(
        row=0, column=0, sticky="e", padx=(0, 6), pady=2)
    ctu_key_entry = tk.Entry(ctu_config_frame, width=34)
    ctu_key_entry.grid(row=0, column=1, sticky="w", pady=2)

    tk.Label(ctu_config_frame, text="Cấu hình in:").grid(
        row=1, column=0, sticky="ne", padx=(0, 6), pady=2)
    ctu_config_rows = tk.Frame(ctu_config_frame)
    ctu_config_rows.grid(row=1, column=1, sticky="w", pady=2)

    # Mỗi dòng: [checkbox bật/tắt] [tên cấu hình] [✕ xoá]. Dòng "In Full" tắt
    # được nhưng không xoá được, nên chỗ nút ✕ của nó là khoảng trống cho thẳng hàng.
    _x_probe = tk.Button(ctu_config_rows, text="✕", width=2)
    CONFIG_X_WIDTH = _x_probe.winfo_reqwidth()
    _x_probe.destroy()

    ctu_config_items = []   # [{"on": BooleanVar, "box": Combobox, "fixed": bool}]

    def remove_config_row(item):
        item["box"].master.destroy()
        ctu_config_items.remove(item)

    def add_config_row(value="", enabled=True, fixed=False):
        row = tk.Frame(ctu_config_rows)
        row.pack(anchor="w", pady=1)

        on = tk.BooleanVar(value=enabled)
        tk.Checkbutton(row, variable=on).pack(side="left")

        box = ttk.Combobox(row, width=32,
                           values=[FULL] if fixed else DEFAULT_SHEET_CONFIGS,
                           state="disabled" if fixed else "normal")
        box.set(value)
        box.pack(side="left")

        item = {"on": on, "box": box, "fixed": fixed}
        if fixed:
            tk.Frame(row, width=CONFIG_X_WIDTH, height=1).pack(side="left", padx=4)
        else:
            tk.Button(row, text="✕", width=2,
                      command=lambda: remove_config_row(item)).pack(side="left", padx=4)
        ctu_config_items.append(item)
        return item

    def set_config_rows(entries):
        """Thay toàn bộ dòng sheet bằng entries [(tên, có bật)]. In Full giữ nguyên."""
        for item in [i for i in ctu_config_items if not i["fixed"]]:
            remove_config_row(item)
        for name, enabled in entries:
            add_config_row(name, enabled)

    def read_config_rows():
        """Các cấu hình đang bật, theo đúng thứ tự hiển thị."""
        return normalize_configs(
            [i["box"].get() for i in ctu_config_items if i["on"].get()])

    def dump_config_rows():
        """Bản lưu xuống settings — giữ cả dòng đang tắt để lần sau còn thấy."""
        return [{"name": i["box"].get().strip(), "on": bool(i["on"].get())}
                for i in ctu_config_items if i["box"].get().strip()]

    def reset_ctu_config():
        """Về mặc định, xoá luôn bản đã lưu để lần mở app sau cũng là mặc định."""
        ctu_key_entry.delete(0, "end")
        ctu_key_entry.insert(0, DEFAULT_FILE_KEY)
        ctu_full_item["on"].set(True)
        set_config_rows([(name, True) for name in DEFAULT_SHEET_CONFIGS])
        set_setting("ctu_file_key", None)
        set_setting("ctu_print_configs", None)

    ctu_config_buttons = tk.Frame(ctu_config_frame)
    ctu_config_buttons.grid(row=2, column=1, sticky="w", pady=(2, 0))
    tk.Button(ctu_config_buttons, text="+ Thêm", width=10,
              command=lambda: add_config_row()).pack(side="left")
    tk.Button(ctu_config_buttons, text="↺ Mặc định", width=12,
              command=reset_ctu_config).pack(side="left", padx=6)

    ctu_full_item = add_config_row(FULL, fixed=True)   # luôn là dòng đầu tiên

    ctu_key_entry.insert(0, get_setting("ctu_file_key") or DEFAULT_FILE_KEY)
    saved_configs = parse_saved_configs(get_setting("ctu_print_configs"))
    if saved_configs is None:
        saved_configs = [(name, True) for name in DEFAULT_PRINT_CONFIGS]
    is_full = lambda name: name.casefold() == FULL.casefold()
    ctu_full_item["on"].set(
        next((on for name, on in saved_configs if is_full(name)), True))
    set_config_rows([(name, on) for name, on in saved_configs if not is_full(name)])

    # Mỗi dòng là 1 công ty phải ký: sheet có chữ đó ở chỗ ký thì cần 1 ảnh (sheet nào cũng cần ít
    # nhất 1), thiếu thì cảnh báo,
    # và nếu đã chọn ảnh thì tự thêm ngay dưới chữ đó.
    ctu_sign_on = tk.BooleanVar(value=get_setting("ctu_signs_on", True))
    ctu_sign_frame = tk.LabelFrame(ctu_config_frame, labelwidget=tk.Checkbutton(
        ctu_config_frame, text="Tự thêm chữ ký vào sheet bị thiếu (mỗi tên ở chỗ ký cần 1 ảnh)", variable=ctu_sign_on))
    ctu_sign_frame.grid(row=0, column=2, rowspan=3, sticky="n", padx=(16, 0))
    ctu_sign_rows = tk.Frame(ctu_sign_frame)
    ctu_sign_rows.pack(padx=6, pady=(2, 0))
    ctu_sign_items = []   # [{"text": Entry, "width": Spinbox, "image": đường dẫn}]

    def add_sign_row(sign):
        row = tk.Frame(ctu_sign_rows)
        row.pack(anchor="w", pady=2)
        item = {"image": sign["image"]}
        line = tk.Frame(row)
        line.pack(side="left")
        tk.Label(line, text="Nằm dưới chữ:").pack(anchor="w")
        item["text"] = tk.Entry(line, width=42)
        item["text"].insert(0, sign["text"])
        item["text"].pack()

        size = tk.Frame(row)
        size.pack(side="left", padx=6)
        tk.Label(size, text="Rộng (cm):").pack(anchor="w")
        item["width"] = tk.Spinbox(size, from_=1, to=15, increment=0.5, width=5)
        item["width"].delete(0, "end")
        item["width"].insert(0, sign["width"])
        item["width"].pack(anchor="w")

        # Khung cố định để có ảnh hay chưa thì các dòng vẫn thẳng cột
        holder = tk.Frame(row, width=100, height=44)
        holder.pack(side="left")
        holder.pack_propagate(False)
        button = tk.Button(holder)
        button.pack(fill="both", expand=True)

        def show_image():
            data = sign_images.preview(item["image"], (90, 36)) if item["image"] else None
            item["photo"] = tk.PhotoImage(data=data) if data else ""   # giữ tham chiếu, không thì ảnh biến mất
            button.config(image=item["photo"], text="🖼 Chọn ảnh…")

        def choose():
            path = filedialog.askopenfilename(parent=root, title="Chọn ảnh chữ ký / con dấu", filetypes=[
                ("Ảnh", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("Tất cả", "*.*")])
            if not path:
                return
            try:
                item["image"] = sign_images.import_image(path)
            except (ValueError, OSError) as e:
                status_label.config(text=f"❌ {e}", fg="red")
                return
            show_image()
            save_signs()

        def remove():
            ctu_sign_items.remove(item)
            row.destroy()
            ctu_sign_rows.config(height=1)   # dòng cuối bị xoá thì khung co lại

        button.config(command=choose)
        show_image()
        tk.Button(row, text="✕", width=2, command=remove).pack(side="left", padx=(6, 0))
        ctu_sign_items.append(item)

    def save_signs():
        """Lưu và trả về cấu hình chữ ký; None nếu có bề rộng không hợp lệ."""
        signs = []
        for item in ctu_sign_items:
            try:
                width = float(item["width"].get().replace(",", "."))
            except ValueError:
                width = 0
            if not 1 <= width <= 15:
                status_label.config(text="❌ Bề rộng chữ ký phải từ 1 đến 15 cm.", fg="red")
                return None
            signs.append({"text": item["text"].get().strip(), "image": item["image"], "width": width})
        set_setting("ctu_signs", signs)
        set_setting("ctu_signs_on", ctu_sign_on.get())
        # Tắt tự thêm thì vẫn cần các dòng chữ để cảnh báo
        return signs if ctu_sign_on.get() else [{**sign, "image": ""} for sign in signs]

    for sign in get_setting("ctu_signs", sign_images.DEFAULT_SIGNS):
        add_sign_row(sign)
    tk.Button(ctu_sign_frame, text="+ Thêm", width=10, command=lambda: add_sign_row(
        {"text": "", "image": "", "width": sign_images.DEFAULT_WIDTH})).pack(anchor="w", padx=6, pady=(2, 6))

    # ✅ Cấu hình số định danh (chỉ hiện ở mode Số định danh)
    SDD_MAX = 50   # mỗi loại — chặn gõ nhầm, vì mỗi số là số thật
    # Mặc định giống webR (webR/formConfig.js, popup.js); sau đó nhớ giá trị dùng lần trước
    SDD_DEFAULT_COUNTS = {"Nhập khẩu": 30}
    SDD_DEFAULT_TAX_CODE = "4601609273"
    SDD_DEFAULT_USERNAME = "docs.halong@gmail.com"
    SDD_DEFAULT_SCRIPT_URL = ("https://script.google.com/macros/s/AKfycby_XxGnTT1NjgSS_rF27FIVZLSw9NHO2uihMrAqc"
                              "-Kvoy-jBHSer-JEW0-HdlgXnR22Vg/exec")
    sdd_config_frame = tk.Frame(root)
    sdd_stop = threading.Event()

    for row, text in enumerate(("Số lượng:", "Đối tượng:", "MST xin cấp:", "Apps Script URL:", "Đăng nhập hải quan:")):
        tk.Label(sdd_config_frame, text=text).grid(row=row, column=0, sticky="e", padx=(0, 6), pady=2)
    sdd_count_row, sdd_target_row, sdd_tax_row = (tk.Frame(sdd_config_frame) for _ in range(3))
    for row, holder in enumerate((sdd_count_row, sdd_target_row, sdd_tax_row)):
        holder.grid(row=row, column=1, sticky="w", pady=2)

    sdd_counts = {}
    saved_counts = get_setting("sdd_counts") or SDD_DEFAULT_COUNTS
    for kind in KINDS:
        tk.Label(sdd_count_row, text=kind).pack(side="left")
        sdd_counts[kind] = tk.Spinbox(sdd_count_row, from_=0, to=SDD_MAX, width=4)
        sdd_counts[kind].delete(0, "end")
        sdd_counts[kind].insert(0, saved_counts.get(kind, 0))
        sdd_counts[kind].pack(side="left", padx=(4, 14))

    sdd_target = tk.StringVar(value=get_setting("sdd_target") or TARGETS[0])
    for target in TARGETS:
        tk.Radiobutton(sdd_target_row, text=target, variable=sdd_target, value=target).pack(side="left")

    sdd_tax_entry = tk.Entry(sdd_tax_row, width=18)
    saved_tax_code = get_setting("sdd_tax_code")   # "" = người dùng cố ý để trống
    sdd_tax_entry.insert(0, SDD_DEFAULT_TAX_CODE if saved_tax_code is None else saved_tax_code)
    sdd_tax_entry.pack(side="left")
    tk.Label(sdd_tax_row, text="(để trống = MST của tài khoản đăng nhập)", fg="gray").pack(side="left", padx=6)

    sdd_url_entry = tk.Entry(sdd_config_frame, width=70)
    sdd_url_entry.insert(0, get_setting("sdd_script_url") or SDD_DEFAULT_SCRIPT_URL)
    sdd_url_entry.grid(row=3, column=1, sticky="w", pady=2)

    # Chỉ để điền sẵn vào trang đăng nhập. Mật khẩu chỉ lưu khi tick "Nhớ mật khẩu", và được Windows mã hoá
    sdd_login_row = tk.Frame(sdd_config_frame)
    sdd_login_row.grid(row=4, column=1, sticky="w", pady=2)
    sdd_user_entry = tk.Entry(sdd_login_row, width=24)
    sdd_user_entry.insert(0, get_setting("sdd_username", SDD_DEFAULT_USERNAME))
    sdd_password_entry = tk.Entry(sdd_login_row, width=18, show="•")
    for text, entry in (("Tài khoản", sdd_user_entry), ("Mật khẩu", sdd_password_entry)):
        tk.Label(sdd_login_row, text=text).pack(side="left")
        entry.pack(side="left", padx=(4, 10))
    saved_password = get_secret("sdd_password")
    sdd_password_entry.insert(0, saved_password)
    sdd_remember = tk.BooleanVar(value=bool(saved_password))
    tk.Checkbutton(sdd_login_row, text="Nhớ mật khẩu", variable=sdd_remember,   # bỏ tick là xoá ngay
                   command=lambda: sdd_remember.get() or set_secret("sdd_password", "")).pack(side="left")
    tk.Label(sdd_login_row, text="(để trống = tự nhập)", fg="gray").pack(side="left")

    def on_sdd_stop():
        sdd_stop.set()
        sdd_stop_button.config(state="disabled", text="Đang dừng…")

    sdd_stop_button = tk.Button(sdd_config_frame, text="■ Dừng", width=12, state="disabled", command=on_sdd_stop)
    sdd_stop_button.grid(row=5, column=1, sticky="w", pady=(2, 0))

    def confirm_sdd():
        """(loại hàng của từng số cần cấp, đối tượng, MST, URL, tài khoản). None nếu nhập sai hoặc không đồng ý."""
        try:
            counts = {kind: int(box.get() or 0) for kind, box in sdd_counts.items()}
        except ValueError:
            counts = {"": -1}
        if not all(0 <= n <= SDD_MAX for n in counts.values()):
            status_label.config(text=f"❌ Số lượng mỗi loại phải là số từ 0 đến {SDD_MAX}.", fg="red")
            return None
        kinds = [kind for kind, n in counts.items() for _ in range(n)]
        if not kinds:
            status_label.config(text="❌ Chưa nhập số lượng cần cấp.", fg="red")
            return None
        script_url = sdd_url_entry.get().strip() or SDD_DEFAULT_SCRIPT_URL   # để trống = mặc định, như webR
        if not script_url.startswith("https://"):
            status_label.config(text="❌ Apps Script URL phải bắt đầu bằng https://", fg="red")
            return None
        lines = "\n".join(f"   • {n} {kind}" for kind, n in counts.items() if n)
        tax_code = sdd_tax_entry.get().strip()
        if not messagebox.askyesno("Cấp số định danh", (
                f"Sẽ xin cấp {len(kinds)} số THẬT trên hệ thống hải quan:\n{lines}\n"
                f"Đối tượng: {sdd_target.get()}\nMST: {tax_code or 'của tài khoản đăng nhập'}\n\n"
                "Mỗi số được gửi lên Google Sheet ngay khi cấp.\n"
                "Số đã cấp không hoàn lại được. Tiếp tục?"), parent=root):
            return None
        set_setting("sdd_target", sdd_target.get())
        set_setting("sdd_tax_code", tax_code)
        set_setting("sdd_counts", counts)
        set_setting("sdd_script_url", None if script_url == SDD_DEFAULT_SCRIPT_URL else script_url)
        user, password = sdd_user_entry.get().strip(), sdd_password_entry.get()
        set_setting("sdd_username", user)
        try:
            set_secret("sdd_password", password if sdd_remember.get() else "")
        except Exception:   # không lưu được thì vẫn chạy, lần sau nhập lại
            logger.exception("Could not remember the password")
        return kinds, sdd_target.get(), tax_code, script_url, (user, password) if user and password else None

    from_frame = tk.Frame(week_frame)
    from_frame.pack(side="left", padx=10)

    tk.Label(from_frame, text="From Date:").pack()
    from_entry = DateEntry(from_frame, width=18, date_pattern="dd/mm/yyyy")
    from_entry.set_date(start_of_week)
    from_entry.pack(pady=2)

    to_frame = tk.Frame(week_frame)
    to_frame.pack(side="left", padx=10)

    tk.Label(to_frame, text="To Date:").pack()
    to_entry = DateEntry(to_frame, width=18, date_pattern="dd/mm/yyyy")
    to_entry.set_date(end_of_week) 
    to_entry.pack(pady=2)

    # 🎂 Bánh kem SNVV — hiện ngay trong cửa sổ chính, thay chỗ nút "Thực hiện"
    first = cake_frame(0)
    CAKE_COLS = max(sum(len(text) for text, _ in row) for row in first)
    CAKE_ROWS = len(first)
    CAKE_FONT_MIN, CAKE_FONT_MAX = 6, 96

    # Khung chiếm hết chỗ trống còn lại; chữ bên trong được canh giữa cả 2 chiều
    cake_holder = tk.Frame(root, bg=root.cget("bg"))
    cake_font = tkfont.Font(family="Consolas", size=16)
    cake_probe = tkfont.Font(family="Consolas", size=16)  # chỉ để đo, không vẽ

    cake_art = tk.Text(cake_holder, font=cake_font, wrap="none",
                       width=CAKE_COLS, height=CAKE_ROWS,
                       bd=0, highlightthickness=0, bg=root.cget("bg"), cursor="arrow")
    cake_art.pack(expand=True)

    def fit_cake_font(_event=None):
        """Phóng chữ to nhất mà vẫn vừa khung — hình nở ra hết phần thừa."""
        avail_w = cake_holder.winfo_width() - 4
        avail_h = cake_holder.winfo_height() - 4
        if avail_w < 20 or avail_h < 20:
            return
        best = CAKE_FONT_MIN
        for size in range(CAKE_FONT_MIN, CAKE_FONT_MAX + 1):
            cake_probe.config(size=size)
            if (CAKE_COLS * cake_probe.measure("0") <= avail_w
                    and CAKE_ROWS * cake_probe.metrics("linespace") <= avail_h):
                best = size
            else:
                break
        # Chỉ đổi khi thật sự khác, tránh <Configure> tự kích hoạt lặp vô tận
        if cake_font.cget("size") != best:
            cake_font.config(size=best)

    cake_holder.bind("<Configure>", fit_cake_font)

    cake_art.tag_configure("candle", foreground="#4dabf7")
    cake_art.tag_configure("cake", foreground="#d6336c")
    cake_art.tag_configure("stem", foreground="#2f9e44")
    for i, color in enumerate(TULIP_COLORS):
        cake_art.tag_configure(f"tulip{i}", foreground=color)
    for i, color in enumerate(SPARKLE_COLORS):
        cake_art.tag_configure(f"sparkle{i}", foreground=color)
    cake_state = {"after_id": None}

    def animate_cake(tick=0):
        cake_art.config(state="normal")
        cake_art.delete("1.0", "end")
        rows = cake_frame(tick)
        for i, row in enumerate(rows):
            for text, tag in row:
                cake_art.insert("end", text, tag)
            if i < len(rows) - 1:
                cake_art.insert("end", "\n")
        cake_art.tag_configure("flame", foreground=("#ff6a00", "#ffb300")[tick % 2])
        cake_art.config(state="disabled")
        cake_state["after_id"] = root.after(180, animate_cake, tick + 1)

    def show_cake():
        cake_holder.pack(after=status_label, fill="both", expand=True, pady=(10, 0))
        root.after_idle(fit_cake_font)
        if cake_state["after_id"] is None:
            animate_cake()

    def hide_cake():
        cake_holder.pack_forget()
        if cake_state["after_id"] is not None:
            root.after_cancel(cake_state["after_id"])
            cake_state["after_id"] = None

    def on_type_change():
        if report_type.get() == "weekly":
            week_frame.pack(before=status_label, pady=5)  # ✅ force position above button
        else:
            week_frame.pack_forget()

        if report_type.get() == "hscheck":
            hs_config_frame.pack(before=status_label, pady=5)
        else:
            hs_config_frame.pack_forget()

        if report_type.get() == "ctu":
            ctu_config_frame.pack(before=status_label, pady=5)
        else:
            ctu_config_frame.pack_forget()

        if report_type.get() == "sdd":
            sdd_config_frame.pack(before=status_label, pady=5)
        else:
            sdd_config_frame.pack_forget()

        if report_type.get() == "snvv":
            hide_actions()
            run_button.pack_forget()
            status_label.config(text="🎂 Sinh Nhật Vui Vẻ <3 <3", fg="red")
            show_cake()
        elif not run_button.winfo_manager():
            hide_cake()
            run_button.pack(after=status_label, pady=10)
            status_label.config(text="Status: Idle", fg="blue")

    tk.Radiobutton(frame, text="Daily", variable=report_type, value="daily",
                   command=on_type_change).pack(side="left", padx=10)

    # tk.Radiobutton(frame, text="Weekly", variable=report_type, value="weekly",
    #                command=on_type_change).pack(side="left", padx=10)

    tk.Radiobutton(frame, text="HS Check", variable=report_type, value="hscheck",
                   command=on_type_change).pack(side="left", padx=10)

    tk.Radiobutton(frame, text="CTU", variable=report_type, value="ctu",
                   command=on_type_change).pack(side="left", padx=10)

    tk.Radiobutton(frame, text="Số định danh", variable=report_type, value="sdd",
                   command=on_type_change).pack(side="left", padx=10)

    # 🎂 Chỉ hiện vào ngày 11/10
    if (today.day, today.month) == (21, 9):
        tk.Radiobutton(frame, text="SNVV", variable=report_type, value="snvv",
                       command=on_type_change).pack(side="left", padx=10)

    status_label = tk.Label(root, text="Status: Idle", fg="blue", wraplength=950)
    status_label.pack(pady=10)

    run_button = tk.Button(root, text="Thực hiện")
    run_button.pack(pady=10)

    # 🔄 Cập nhật app từ GitHub Releases
    def on_update():
        if str(run_button["state"]) == "disabled":
            messagebox.showinfo("Cập nhật", "Đang xử lý, hãy đợi xong rồi cập nhật.", parent=root)
            return
        update_button.config(state="disabled")
        run_button.config(state="disabled")
        status_label.config(text="🔄 Đang kiểm tra bản mới…", fg="blue")

        def finish(message, color="blue"):
            status_label.config(text=message, fg=color)
            update_button.config(state="normal")
            run_button.config(state="normal")

        def in_background(work, on_success):
            def task():
                try:
                    result = work()
                except Exception as e:
                    logger.exception("Update failed")
                    message = f"❌ Lỗi cập nhật: {e}"
                    root.after(0, lambda: finish(message, "red"))
                else:
                    root.after(0, lambda: on_success(result))

            threading.Thread(target=task, daemon=True).start()

        def show_progress(percent):
            root.after(0, lambda: status_label.config(text=f"⬇️ Đang tải bản mới… {percent}%"))

        def checked(update):
            if update is None:
                finish(f"✅ Đang dùng bản mới nhất (v{VERSION}).")
            elif messagebox.askyesno(
                "Cập nhật",
                f"Có bản mới v{update['version']} (đang dùng v{VERSION}).\nTải và cài đặt ngay?",
                parent=root,
            ):
                in_background(lambda: updater.install(update, show_progress), installed)
            else:
                finish("Status: Idle")

        def installed(_):
            messagebox.showinfo("Cập nhật", "Đã cập nhật xong. Bấm OK để mở lại app.", parent=root)
            try:
                updater.restart()
            except OSError as e:
                logger.exception("Failed to restart after update")
                finish(f"✅ Đã cập nhật, hãy tự mở lại app ({e})")
                return
            root.destroy()

        in_background(updater.check_for_update, checked)

    update_button = tk.Button(root, text="🔄 Cập nhật", command=on_update)
    update_button.place(relx=1.0, x=-10, y=10, anchor="ne")

    # Tự kiểm tra khi mở app; lỗi mạng thì im lặng, người dùng vẫn bấm nút được
    def auto_check():
        def task():
            try:
                update = updater.check_for_update()
                if update:
                    root.after(0, lambda: update_button.config(
                        text=f"🔔 Có bản mới v{update['version']}", bg="#ffd43b"))
            except Exception as e:
                logger.debug(f"Auto update check failed: {e}")

        threading.Thread(target=task, daemon=True).start()

    root.after(1000, auto_check)

    # Nguồn mã HS: cấu hình đi kèm app hoặc bản đồng bộ từ Google Sheet
    hs_source_label = tk.Label(hs_config_frame, text="", fg="gray")
    hs_source_label.pack(pady=2)

    hs_button_frame = tk.Frame(hs_config_frame)
    hs_button_frame.pack()

    def refresh_hs_source():
        info = describe_hs_codes()
        if info["source"] == "sheet":
            text = f"Mã HS: Google Sheet — {info['count']} mã (đồng bộ {info['synced_at']})"
        else:
            text = f"Mã HS: cấu hình trong máy — {info['count']} mã"
        hs_source_label.config(text=text)

    def on_sync_hs():
        url = get_sheet_url()
        if not url:
            url = simpledialog.askstring(
                "Đồng bộ từ Sheet",
                "Dán URL web app Google Sheet (.../exec):",
                parent=root,
            )
            if not url or not url.strip():
                return
            url = url.strip()

        hs_sync_button.config(state="disabled")
        hs_reset_button.config(state="disabled")
        status_label.config(text="🔄 Đang đồng bộ mã HS từ Sheet…", fg="blue")

        def task():
            try:
                codes = sync_hs_codes_from_sheet(url)
                set_sheet_url(url)
                logger.info(f"Synced {len(codes)} HS code(s) from sheet")
                message = f"✅ Đã đồng bộ {len(codes)} mã HS từ Sheet."
                color = "blue"
            except Exception as e:
                logger.exception("Failed to sync HS codes from sheet")
                message = f"❌ Lỗi đồng bộ mã HS: {e}"
                color = "red"

            def done():
                status_label.config(text=message, fg=color)
                refresh_hs_source()
                hs_sync_button.config(state="normal")
                hs_reset_button.config(state="normal")

            root.after(0, done)

        threading.Thread(target=task, daemon=True).start()

    def on_reset_hs():
        try:
            removed = reset_hs_codes()
        except OSError as e:
            logger.exception("Failed to reset HS codes")
            status_label.config(text=f"❌ Không xoá được bản đồng bộ: {e}", fg="red")
            return
        refresh_hs_source()
        status_label.config(
            text="↩️ Đã quay về cấu hình mã HS trong máy." if removed
            else "ℹ️ Đang dùng cấu hình mã HS trong máy.",
            fg="blue",
        )

    def on_view_hs():
        info = describe_hs_codes()
        codes = list_active_hs_codes()

        top = tk.Toplevel(root)
        top.title("Danh sách mã HS")
        top.geometry("340x480")
        top.transient(root)
        try:
            top.iconbitmap(get_resource_path("resources/logo.ico"))
        except tk.TclError:
            pass

        source = (f"Google Sheet — đồng bộ {info['synced_at']}"
                  if info["source"] == "sheet" else "Cấu hình trong máy")
        tk.Label(top, text=f"{source} — {len(codes)} mã").pack(pady=8)

        list_frame = tk.Frame(top)
        list_frame.pack(fill="both", expand=True, padx=10)
        hs_list_scroll = tk.Scrollbar(list_frame, orient="vertical")
        hs_listbox = tk.Listbox(list_frame, selectmode="extended",
                                yscrollcommand=hs_list_scroll.set)
        hs_list_scroll.config(command=hs_listbox.yview)
        hs_list_scroll.pack(side="right", fill="y")
        hs_listbox.pack(side="left", fill="both", expand=True)
        for code in codes:
            hs_listbox.insert(tk.END, code)

        def copy_all():
            root.clipboard_clear()
            root.clipboard_append("\n".join(codes))
            status_label.config(text=f"📋 Đã copy {len(codes)} mã HS.", fg="blue")

        popup_buttons = tk.Frame(top)
        popup_buttons.pack(pady=8)
        tk.Button(popup_buttons, text="📋 Copy tất cả", width=14,
                  command=copy_all).pack(side="left", padx=6)
        tk.Button(popup_buttons, text="Đóng", width=10,
                  command=top.destroy).pack(side="left", padx=6)

    hs_view_button = tk.Button(hs_button_frame, text="📋 Xem danh sách mã HS",
                               width=22, command=on_view_hs)
    hs_view_button.pack(side="left", padx=8)
    hs_sync_button = tk.Button(hs_button_frame, text="🔄 Đồng bộ từ Sheet",
                               width=22, command=on_sync_hs)
    hs_sync_button.pack(side="left", padx=8)
    hs_reset_button = tk.Button(hs_button_frame, text="↩️ Reset về cấu hình trong máy",
                                width=28, command=on_reset_hs)
    hs_reset_button.pack(side="left", padx=8)

    refresh_hs_source()

    # Action buttons — hidden until data is ready
    action_frame = tk.Frame(root)
    _state = {"reports": []}  # [(thư mục ngày, grouped)]

    def on_excel():
        def task():
            try:
                reports = _state["reports"]
                for folder, grouped in reports:
                    export_excel(folder, grouped, status_label)
                if len(reports) > 1:
                    status_label.config(text=f"✅ Đã lưu {len(reports)} file, mỗi file trong thư mục của nó.")
            except Exception as e:
                logger.exception("Failed to export Excel report")
                status_label.config(text=f"❌ Lỗi xuất file: {e}", fg="red")

        threading.Thread(target=task, daemon=True).start()

    tk.Button(action_frame, text="Xuất file Excel", width=18, command=on_excel).pack(side="left", padx=8)

    # Copyable results table — hidden until data is ready
    table_columns = ["method", "nvlCode", "declareCode", "date", "routeType", "internalCode"]
    table_headers = {
        "method": "Loại hàng",
        "nvlCode": "NVL",
        "declareCode": "Số TK",
        "date": "Ngày",
        "routeType": "Luồng",
        "internalCode": "Số QL nội bộ",
    }

    table_frame = tk.Frame(root)

    tree = ttk.Treeview(table_frame, columns=table_columns, show="headings", height=12)
    for col in table_columns:
        tree.heading(col, text=table_headers[col])
        tree.column(col, width=90, anchor="w")

    vsb = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    table_frame.grid_rowconfigure(0, weight=1)
    table_frame.grid_columnconfigure(0, weight=1)

    def on_cell_click(event):
        tree = event.widget
        if tree.identify_region(event.x, event.y) != "cell":
            return
        row_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        tree.selection_set(row_id)
        tree.focus(row_id)

        col_index = int(col_id.replace("#", "")) - 1
        if not (0 <= col_index < len(tree["columns"])):
            return
        value = tree.set(row_id, tree["columns"][col_index])
        root.clipboard_clear()
        root.clipboard_append(str(value))
        status_label.config(text=f"📋 Đã copy: {value}", fg="blue")

    tree.bind("<Button-1>", on_cell_click)

    # CTU print results — mỗi file Excel là 1 nhóm: dòng tiêu đề mang tên file
    # kèm nút mở thư mục/file gốc, bên dưới là 1 dòng cho mỗi PDF đã xuất.
    ctu_frame = tk.Frame(root)

    CTU_INDENT = 3              # bề ngang thụt đầu dòng con, tính bằng ký tự
    CTU_PDF_NAME_WIDTH = 30
    CTU_STATUS_WIDTH = 26
    CTU_BTN_WIDTH = 15          # mọi nút cùng bề ngang để 2 cụm thẳng cột
    CTU_BTN_PADS = ((6, 2), (6, 8))
    CTU_ATTACH_LABEL = "📎 Gắn thể/Bill"

    # width tính bằng ký tự, còn wraplength/spacer tính bằng pixel — đo bằng mẫu
    def probe_width(widget):
        width = widget.winfo_reqwidth()
        widget.destroy()
        return width

    CTU_STATUS_WRAP = probe_width(tk.Label(ctu_frame, width=CTU_STATUS_WIDTH)) - 4
    CTU_INDENT_PX = probe_width(tk.Label(ctu_frame, width=CTU_INDENT))
    # Cụm 2 nút của dòng con và của dòng tiêu đề rộng bằng nhau
    CTU_BUTTONS_PX = sum(
        probe_width(tk.Button(ctu_frame, width=CTU_BTN_WIDTH)) + pad_l + pad_r
        for pad_l, pad_r in CTU_BTN_PADS)

    CTU_GROUP_FONT = tkfont.nametofont("TkDefaultFont").copy()
    CTU_GROUP_FONT.configure(weight="bold")

    # Tên file Excel ở dòng tiêu đề trải hết phần cột của dòng con. Phải đo bằng
    # pixel: 3 label con mỗi cái cộng thêm padding riêng nên 1 label rộng
    # (3+30+26) ký tự vẫn hụt so với chúng, và font đậm lại rộng hơn font thường.
    CTU_GROUP_NAME_PX = (CTU_INDENT_PX
                         + probe_width(tk.Label(ctu_frame, width=CTU_PDF_NAME_WIDTH))
                         + probe_width(tk.Label(ctu_frame, width=CTU_STATUS_WIDTH)))
    _h_probe = tk.Label(ctu_frame, text="X", font=CTU_GROUP_FONT)
    CTU_GROUP_NAME_H = _h_probe.winfo_reqheight()
    _h_probe.destroy()

    ctu_header = tk.Frame(ctu_frame)
    ctu_header.grid(row=0, column=0)
    tk.Frame(ctu_header, width=CTU_INDENT_PX, height=1).pack(side="left")
    tk.Label(ctu_header, text="File PDF", width=CTU_PDF_NAME_WIDTH,
             anchor="w").pack(side="left")
    tk.Label(ctu_header, text="Status", width=CTU_STATUS_WIDTH,
             anchor="center").pack(side="left")
    # Spacer khớp bề ngang cụm nút để header thẳng hàng với các dòng bên dưới
    tk.Frame(ctu_header, width=CTU_BUTTONS_PX, height=1).pack(side="left")

    ctu_canvas = tk.Canvas(ctu_frame, height=260, highlightthickness=0)
    ctu_scroll = tk.Scrollbar(ctu_frame, orient="vertical", command=ctu_canvas.yview)
    ctu_canvas.configure(yscrollcommand=ctu_scroll.set)
    ctu_canvas.grid(row=1, column=0, sticky="nsew")
    ctu_scroll.grid(row=1, column=1, sticky="ns")
    ctu_frame.grid_rowconfigure(1, weight=1)
    ctu_frame.grid_columnconfigure(0, weight=1)

    ctu_rows = tk.Frame(ctu_canvas)
    ctu_rows_window = ctu_canvas.create_window((0, 0), window=ctu_rows, anchor="nw")
    ctu_rows.bind("<Configure>",
                  lambda e: ctu_canvas.configure(scrollregion=ctu_canvas.bbox("all")))
    ctu_canvas.bind("<Configure>",
                    lambda e: ctu_canvas.itemconfigure(ctu_rows_window, width=e.width))

    def on_ctu_wheel(event):
        ctu_canvas.yview_scroll(int(-event.delta / 120), "units")

    ctu_canvas.bind("<Enter>", lambda e: ctu_canvas.bind_all("<MouseWheel>", on_ctu_wheel))
    ctu_canvas.bind("<Leave>", lambda e: ctu_canvas.unbind_all("<MouseWheel>"))

    ctu_row_data = {}
    ctu_groups = {}   # đường dẫn file Excel -> Frame chứa các dòng PDF của nó
    # Style gắn file dùng chung cho cả phiên — nhớ lựa chọn lần gắn gần nhất
    attach_style = dict(DEFAULT_STYLE)

    def attach_label(count):
        return f"📎 {count} file" if count else CTU_ATTACH_LABEL

    def add_hover(button):
        """Sáng nền khi rê chuột để nút trông bấm được."""
        idle_bg = button.cget("background")
        button.bind("<Enter>", lambda e: button.winfo_exists()
                    and button["state"] == "normal" and button.config(background="#dce9fb"))
        button.bind("<Leave>", lambda e: button.winfo_exists()
                    and button.config(background=idle_bg))

    def add_tooltip(widget, text_getter):
        """Hiện full text khi rê chuột — status lỗi thường dài hơn bề rộng cột."""
        state = {"win": None}

        def show(_event):
            text = text_getter()
            if not text or state["win"]:
                return
            win = tk.Toplevel(widget)
            win.wm_overrideredirect(True)
            win.wm_geometry(
                f"+{widget.winfo_rootx()}+{widget.winfo_rooty() + widget.winfo_height() + 4}")
            tk.Label(win, text=text, background="#ffffe0", relief="solid", borderwidth=1,
                     justify="left", wraplength=460, padx=6, pady=3).pack()
            state["win"] = win

        def hide(_event):
            if state["win"]:
                state["win"].destroy()
                state["win"] = None

        widget.bind("<Enter>", show)
        widget.bind("<Leave>", hide)
        widget.bind("<Destroy>", hide)

    row_background = ctu_frame.cget("background")

    def set_row_status(data, text):
        """Ghi status lên dòng: lỗi thì đỏ, cần kiểm tra lại thì cam. Text dài tự
        xuống dòng, không cắt chữ."""
        color = "red" if text.startswith("❌") else "#c2410c" if "⚠️" in text else "black"
        # Thiếu chữ ký số, hoặc chữ ký do app tự thêm, thì tô nền cho nổi hẳn
        unsigned = NO_PICTURE in text or SIGN_ADDED in text
        data["status_label"].config(text=text, fg="red" if unsigned else color,
                                    bg="#ffe066" if unsigned else row_background)

    def open_path(path):
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            status_label.config(text=f"❌ Không tìm thấy file: {path}", fg="red")

    def add_ctu_group(excel_path):
        """Dòng tiêu đề của 1 file Excel + khung chứa các dòng PDF của nó."""
        block = tk.Frame(ctu_rows)
        block.pack(pady=(6, 0))

        head = tk.Frame(block)
        head.pack()

        # Khung khoá cứng theo pixel để cụm nút của tiêu đề thẳng cột với dòng con
        holder = tk.Frame(head, width=CTU_GROUP_NAME_PX, height=CTU_GROUP_NAME_H)
        holder.pack(side="left")
        holder.pack_propagate(False)
        name_lbl = tk.Label(holder, text=f"▼ {os.path.basename(excel_path)}",
                            anchor="w", font=CTU_GROUP_FONT)
        name_lbl.pack(side="left", fill="both", expand=True)
        add_tooltip(name_lbl, lambda: excel_path)

        folder_btn = tk.Button(head, text="📂 Mở thư mục", width=CTU_BTN_WIDTH,
                               command=lambda: open_path(os.path.dirname(excel_path)))
        folder_btn.pack(side="left", padx=CTU_BTN_PADS[0])
        add_hover(folder_btn)

        excel_btn = tk.Button(head, text="📄 File Gốc", width=CTU_BTN_WIDTH,
                              command=lambda: open_path(excel_path))
        excel_btn.pack(side="left", padx=CTU_BTN_PADS[1])
        add_hover(excel_btn)

        body = tk.Frame(block)
        body.pack()
        ctu_groups[excel_path] = body
        return body

    def add_ctu_row(excel_path, pdf_path, status, page_count, config):
        # run_ctu_batch trả kết quả gom theo từng file nên nhóm luôn liền mạch
        body = ctu_groups.get(excel_path) or add_ctu_group(excel_path)

        row = tk.Frame(body)
        row.pack(pady=1)
        tk.Frame(row, width=CTU_INDENT_PX, height=1).pack(side="left")

        # In hỏng thì chưa có file nào để đặt tên — hiện tên cấu hình thay vào
        pdf_name = (os.path.splitext(os.path.basename(pdf_path))[0]
                    if pdf_path else config)
        name_lbl = tk.Label(row, text=pdf_name, width=CTU_PDF_NAME_WIDTH, anchor="w")
        name_lbl.pack(side="left")
        add_tooltip(name_lbl, lambda: pdf_path or config)

        status_lbl = tk.Label(row, width=CTU_STATUS_WIDTH, anchor="center",
                              wraplength=CTU_STATUS_WRAP, justify="center")
        status_lbl.pack(side="left")

        pdf_btn = tk.Button(row, text="📄 Mở PDF", width=CTU_BTN_WIDTH,
                            command=lambda: open_path(pdf_path))
        pdf_btn.pack(side="left", padx=CTU_BTN_PADS[0])
        add_hover(pdf_btn)

        attach_btn = tk.Button(row, text=attach_label(0), width=CTU_BTN_WIDTH,
                               command=lambda: open_attach_dialog(row))
        attach_btn.pack(side="left", padx=CTU_BTN_PADS[1])
        add_hover(attach_btn)

        has_pdf = bool(pdf_path) and os.path.exists(pdf_path)
        if not has_pdf:
            pdf_btn.config(state="disabled")
            attach_btn.config(state="disabled")

        data = {
            "excel": excel_path,
            "pdf": pdf_path,
            "base_pages": page_count,
            "attachments": [],
            "warning": "".join(status.partition("\n")[1:]),  # còn giữ sau khi gắn file
            "status_label": status_lbl,
            "attach_button": attach_btn,
        }
        ctu_row_data[row] = data
        set_row_status(data, status)

    def insert_ctu_row(excel_path, pdf_path, status, page_count=0, config=""):
        root.after(0, lambda: add_ctu_row(excel_path, pdf_path, status, page_count, config))

    def clear_ctu_rows():
        for child in ctu_rows.winfo_children():
            child.destroy()
        ctu_row_data.clear()
        ctu_groups.clear()

    def merge_attachments(item, files, style):
        data = ctu_row_data.get(item)
        if not data:
            return
        name = os.path.basename(data["excel"])
        run_button.config(state="disabled")
        status_label.config(text=f"📎 Đang gắn {len(files)} file vào {name}…", fg="black")

        def fail(message):
            def show():
                # Ghi lỗi lên chính dòng đó, không chỉ ở thanh status dưới cùng
                set_row_status(data, f"❌ {message}")
                status_label.config(text=f"❌ {name}: {message}", fg="red")
            root.after(0, show)

        def task():
            try:
                total = attach_files_to_pdf(data["pdf"], files, data["base_pages"], style)
            except AttachError as e:
                fail(str(e))
            except Exception as e:
                logger.exception(f"Failed to attach files to {data['pdf']}")
                fail(describe_error(e, data["pdf"]))
            else:
                def done():
                    data["attachments"] = list(files)
                    set_row_status(data, f"OK Page: {total}" + data["warning"])
                    data["attach_button"].config(text=attach_label(len(files)))
                    status_label.config(
                        text=f"✅ Đã gắn {len(files)} file vào {name} ({total} trang)",
                        fg="black")
                root.after(0, done)
            finally:
                root.after(0, lambda: run_button.config(state="normal"))

        threading.Thread(target=task, daemon=True).start()

    def open_attach_dialog(item):
        data = ctu_row_data[item]
        selected = list(data["attachments"])

        dialog = tk.Toplevel(root)
        dialog.title(f"Gắn file/Bill — {os.path.basename(data['excel'])}")
        dialog.transient(root)
        dialog.resizable(False, False)

        # --- Style áp cho file Word / Excel khi convert sang PDF ---
        style_frame = tk.LabelFrame(dialog, text="Style cho file Word / Excel")
        style_frame.pack(padx=10, pady=(10, 6), fill="x")

        orientation_var = tk.StringVar(value=attach_style["orientation"])
        paper_var = tk.StringVar(value=attach_style["paper"])
        fit_width_var = tk.BooleanVar(value=attach_style["fit_width"])

        orient_row = tk.Frame(style_frame)
        orient_row.pack(padx=8, pady=(6, 2), fill="x")
        tk.Label(orient_row, text="Hướng giấy:", width=12, anchor="w").pack(side="left")
        for label, value in (("Giữ nguyên", "keep"), ("Dọc", "portrait"), ("Ngang", "landscape")):
            tk.Radiobutton(orient_row, text=label, variable=orientation_var,
                           value=value).pack(side="left")

        paper_row = tk.Frame(style_frame)
        paper_row.pack(padx=8, pady=2, fill="x")
        tk.Label(paper_row, text="Khổ giấy:", width=12, anchor="w").pack(side="left")
        for label, value in (("Giữ nguyên", "keep"), ("A4", "a4"), ("Letter", "letter")):
            tk.Radiobutton(paper_row, text=label, variable=paper_var,
                           value=value).pack(side="left")

        tk.Checkbutton(style_frame, text="Vừa 1 trang theo chiều ngang (chỉ Excel)",
                       variable=fit_width_var).pack(padx=8, pady=(2, 8), anchor="w")

        def current_style():
            return {
                "orientation": orientation_var.get(),
                "paper": paper_var.get(),
                "fit_width": fit_width_var.get(),
            }

        # --- Xem trước: CIPL gốc + các file đính kèm, kèm số trang ---
        preview_frame = tk.LabelFrame(dialog, text="Xem trước thứ tự trang")
        preview_frame.pack(padx=10, fill="both", expand=True)

        preview_columns = ("name", "kind", "pages")
        preview_tree = ttk.Treeview(preview_frame, columns=preview_columns,
                                    show="headings", height=8, selectmode="extended")
        preview_tree.heading("name", text="Thành phần")
        preview_tree.heading("kind", text="Loại")
        preview_tree.heading("pages", text="Số trang")
        preview_tree.column("name", width=330, anchor="w")
        preview_tree.column("kind", width=70, anchor="center")
        preview_tree.column("pages", width=80, anchor="center")
        preview_vsb = ttk.Scrollbar(preview_frame, orient="vertical",
                                    command=preview_tree.yview)
        preview_tree.configure(yscrollcommand=preview_vsb.set)
        preview_tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=6)
        preview_vsb.grid(row=0, column=1, sticky="ns", padx=(0, 8), pady=6)
        preview_frame.grid_rowconfigure(0, weight=1)
        preview_frame.grid_columnconfigure(0, weight=1)

        total_label = tk.Label(preview_frame, text="", anchor="w", fg="blue")
        total_label.grid(row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=(0, 6))

        # item id của dòng CIPL -> không cho xoá
        base_item = None

        def refresh():
            nonlocal base_item
            preview_tree.delete(*preview_tree.get_children())
            base_item = preview_tree.insert(
                "", "end",
                values=(f"{os.path.basename(data['pdf'])} (bản in gốc)", "PDF",
                        data["base_pages"]),
            )
            total = data["base_pages"]
            unknown = 0
            for path in selected:
                pages = probe_page_count(path)
                if pages is None:
                    unknown += 1
                    shown = "?"
                else:
                    total += pages
                    shown = pages
                preview_tree.insert(
                    "", "end",
                    values=(os.path.basename(path), kind_of(path) or "?", shown),
                )
            if unknown:
                total_label.config(
                    text=f"Tổng: ≈ {total}+ trang "
                         f"({unknown} file Word/Excel chỉ biết số trang sau khi convert)")
            else:
                total_label.config(text=f"Tổng: {total} trang")

        refresh()

        def add_files():
            paths = filedialog.askopenfilenames(parent=dialog, title="Chọn file để gắn",
                                                filetypes=FILE_TYPES)
            for path in paths:
                if path not in selected:
                    selected.append(path)
            refresh()

        def remove_file():
            children = preview_tree.get_children()
            indexes = sorted(
                (children.index(i) - 1 for i in preview_tree.selection() if i != base_item),
                reverse=True,
            )
            for index in indexes:
                del selected[index]
            refresh()

        btn_frame = tk.Frame(dialog)
        btn_frame.pack(padx=10, pady=8, fill="x")
        tk.Button(btn_frame, text="➕ Thêm file…", width=14,
                  command=add_files).pack(side="left")
        tk.Button(btn_frame, text="🗑️ Xoá", width=10,
                  command=remove_file).pack(side="left", padx=6)

        def confirm():
            files = list(selected)
            style = current_style()
            attach_style.update(style)  # nhớ lựa chọn cho lần gắn sau
            dialog.destroy()
            merge_attachments(item, files, style)

        action = tk.Frame(dialog)
        action.pack(padx=10, pady=(0, 10), fill="x")
        tk.Button(action, text="✅ Gộp vào PDF", width=16,
                  command=confirm).pack(side="right")
        tk.Button(action, text="Huỷ", width=10,
                  command=dialog.destroy).pack(side="right", padx=6)

        dialog.grab_set()
        dialog.wait_window()

    # HS Check results — mỗi file 1 dòng kèm nút mở file
    hs_frame = tk.Frame(root)

    hs_header = tk.Frame(hs_frame)
    hs_header.grid(row=0, column=0)
    tk.Label(hs_header, text="File", width=60, anchor="w").pack(side="left")
    tk.Label(hs_header, text="Số ô highlight", width=14, anchor="center").pack(side="left")
    # Spacer khớp độ rộng cột nút "Mở file" để header thẳng hàng với các dòng
    probe = tk.Button(hs_header, text="📂 Mở file", width=12)
    tk.Frame(hs_header, width=probe.winfo_reqwidth() + 12, height=1).pack(side="left")
    probe.destroy()

    hs_canvas = tk.Canvas(hs_frame, height=240, highlightthickness=0)
    hs_scroll = tk.Scrollbar(hs_frame, orient="vertical", command=hs_canvas.yview)
    hs_canvas.configure(yscrollcommand=hs_scroll.set)
    hs_canvas.grid(row=1, column=0, sticky="nsew")
    hs_scroll.grid(row=1, column=1, sticky="ns")
    hs_frame.grid_rowconfigure(1, weight=1)
    hs_frame.grid_columnconfigure(0, weight=1)

    hs_rows = tk.Frame(hs_canvas)
    hs_rows_window = hs_canvas.create_window((0, 0), window=hs_rows, anchor="nw")
    hs_rows.bind("<Configure>",
                 lambda e: hs_canvas.configure(scrollregion=hs_canvas.bbox("all")))
    hs_canvas.bind("<Configure>",
                   lambda e: hs_canvas.itemconfigure(hs_rows_window, width=e.width))

    def on_hs_wheel(event):
        hs_canvas.yview_scroll(int(-event.delta / 120), "units")

    hs_canvas.bind("<Enter>", lambda e: hs_canvas.bind_all("<MouseWheel>", on_hs_wheel))
    hs_canvas.bind("<Leave>", lambda e: hs_canvas.unbind_all("<MouseWheel>"))

    def open_hs_file(file_path):
        if os.path.exists(file_path):
            os.startfile(file_path)
        else:
            status_label.config(text=f"❌ Không tìm thấy file: {file_path}", fg="red")

    def add_hs_row(file_path, highlighted_count):
        row = tk.Frame(hs_rows)
        row.pack(pady=1)
        tk.Label(row, text=os.path.basename(file_path), width=60, anchor="w").pack(side="left")
        tk.Label(row, text=str(highlighted_count), width=14, anchor="center").pack(side="left")
        tk.Button(row, text="📂 Mở file", width=12,
                  command=lambda p=file_path: open_hs_file(p)).pack(side="left", padx=6)

    def clear_hs_rows():
        for child in hs_rows.winfo_children():
            child.destroy()

    def insert_hs_row(file_path, highlighted_count):
        root.after(0, lambda: add_hs_row(file_path, highlighted_count))


    # Kết quả cấp số định danh — bấm vào ô để copy như bảng Daily
    sdd_frame = tk.Frame(root)
    # Chỉ hiện khi có số chưa gửi được lên Google Sheet
    sdd_open_button = tk.Button(sdd_frame, text="📄 Mở file số chưa gửi", command=lambda: open_path(_state["sdd_path"]))
    sdd_tree = ttk.Treeview(sdd_frame, show="headings", height=12,
                            columns=("stt", "code", "kind", "target", "taxCode", "issuedAt"))
    for col, text, width in (("stt", "STT", 50), ("code", "Số định danh", 180), ("kind", "Loại hàng hóa", 120),
                             ("target", "Đối tượng", 100), ("taxCode", "MST", 130), ("issuedAt", "Ngày cấp", 160)):
        sdd_tree.heading(col, text=text)
        sdd_tree.column(col, width=width, anchor="w")
    sdd_scroll = ttk.Scrollbar(sdd_frame, orient="vertical", command=sdd_tree.yview)
    sdd_tree.configure(yscrollcommand=sdd_scroll.set)
    sdd_scroll.pack(side="right", fill="y")
    sdd_tree.pack(side="left", fill="both", expand=True)
    sdd_tree.bind("<Button-1>", on_cell_click)

    def set_status(text, color="blue"):
        root.after(0, lambda: status_label.config(text=text, fg=color))

    def add_sdd_row(number):
        item = sdd_tree.insert("", "end", values=[
            len(sdd_tree.get_children()) + 1, number["code"], number["kind"], number["target"],
            number["taxCode"], number["issuedAt"]])
        sdd_tree.see(item)

    def start_sdd():
        sdd_stop.clear()
        sdd_stop_button.config(state="normal")
        sdd_open_button.pack_forget()
        sdd_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def finish_sdd(sent, path, problem, wanted):
        sdd_stop_button.config(state="disabled", text="■ Dừng")
        done = f"Đã cấp {len(sdd_tree.get_children())}/{wanted} số, Apps Script đã nhận {sent} số."
        if path:
            _state["sdd_path"] = str(path)
            sdd_open_button.pack(before=sdd_scroll, pady=(0, 6))
        if problem:
            status_label.config(text=f"⚠️ {problem}\n{done}", fg="red")
        else:
            status_label.config(text=f"✅ {done}", fg="blue")

    def add_table_rows(grouped):
        for method, items in grouped.items():
            for data in items:
                # Lô chưa có số TK không vào file Excel, nhưng phải hiện ở đây để người dùng biết
                row = [
                    method.upper(),
                    data.get("nvlCode", ""),
                    data.get("declareCode") or "⚠️ Không có số TK",
                    format_date_only(data.get("date")),
                    format_route_type(data.get("routeType"), data.get("date")),
                    data.get("internalCode", ""),
                ]
                tree.insert("", "end", values=row)

    def show_actions(reports):
        _state["reports"] = reports
        action_frame.pack(pady=6)
        tree.delete(*tree.get_children())
        for _, grouped in reports:
            add_table_rows(grouped)
        table_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def hide_actions():
        action_frame.pack_forget()
        table_frame.pack_forget()
        tree.delete(*tree.get_children())
        ctu_frame.pack_forget()
        clear_ctu_rows()
        hs_frame.pack_forget()
        clear_hs_rows()
        sdd_frame.pack_forget()
        sdd_tree.delete(*sdd_tree.get_children())

    def show_ctu_results():
        ctu_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def show_hs_results():
        hs_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def start_process():
        folders = parse_folders(folder_entry.get())
        selected_type = report_type.get()

        if selected_type == "sdd":
            folders = []   # mode này gửi lên Google Sheet, không dùng thư mục
        missing = [str(f) for f in folders if not f.is_dir()]
        if missing:
            status_label.config(text=f"❌ Không tìm thấy thư mục: {', '.join(missing)}", fg="red")
            return

        ctu_file_key = ctu_key_entry.get().strip()
        ctu_print_configs = read_config_rows()
        if selected_type == "ctu":
            if not ctu_file_key:
                # Key rỗng sẽ khớp MỌI file .xls* trong cây thư mục — chặn lại
                status_label.config(text="❌ Chưa nhập từ khoá tên file cần in.", fg="red")
                ctu_key_entry.focus_set()
                return
            if not ctu_print_configs:
                status_label.config(text="❌ Chưa bật cấu hình in nào.", fg="red")
                return
            ctu_signs = save_signs()
            if ctu_signs is None:
                return
            # Nhớ lại cho lần mở app sau — nút "↺ Mặc định" xoá bản lưu này
            set_setting("ctu_file_key", ctu_file_key)
            set_setting("ctu_print_configs", dump_config_rows())

        sdd_args = None
        if selected_type == "sdd":
            sdd_args = confirm_sdd()
            if not sdd_args:
                return

        if folders or sdd_args:
            hide_actions()
            run_button.config(state="disabled")
            status_label.config(fg="blue")

            def task():
                try:
                    if selected_type == "daily":
                        problems = []
                        reports = [(f, collect_daily_data(f, status_label, problems)) for f in folders]
                        if problems:
                            more = ", …" if len(problems) > 3 else ""
                            status_label.config(
                                text=f"⚠️ Đã xử lý xong, {len(problems)} mục không đọc được: "
                                     + ", ".join(problems[:3]) + more,
                                fg="red")
                        else:
                            status_label.config(text="✅ Đã xử lý xong. Chọn hành động tiếp theo.")
                        root.after(0, lambda: show_actions(reports))
                    # elif selected_type == "weekly":
                    #     from_date = from_entry.get()
                    #     to_date = to_entry.get()
                    #     logger.debug(f"Weekly report range: {from_date} -> {to_date}")
                    #     if (validate_date(from_date, to_date, status_label, run_button)):
                    #         create_weekly_report(Path(folder_path), from_date, to_date, status_label)
                    elif selected_type == "hscheck":
                        status_label.config(text="🔍 Đang quét file CARGOES_LIST…")
                        root.after(0, show_hs_results)
                        run_hs_check(folders, status_label, row_callback=insert_hs_row)
                    elif selected_type == "ctu":
                        status_label.config(text="🖨️ Đang in CTU…")
                        root.after(0, show_ctu_results)
                        run_ctu_batch(folders, status_label,
                                      row_callback=insert_ctu_row,
                                      file_key=ctu_file_key,
                                      print_configs=ctu_print_configs,
                                      signs=ctu_signs)
                    elif selected_type == "sdd":
                        root.after(0, start_sdd)
                        result = issue_numbers(
                            *sdd_args, on_status=set_status,
                            on_number=lambda number: root.after(0, add_sdd_row, number), stop=sdd_stop)
                        root.after(0, finish_sdd, *result, len(sdd_args[0]))
                except Exception as e:
                    logger.exception("Failed to run report")
                    status_label.config(text=f"❌ Lỗi: {e}", fg="red")
                finally:
                    run_button.config(state="normal")

            threading.Thread(target=task, daemon=True).start()
        else:
            status_label.config(text="Please select a folder!", fg="red")    

    run_button.config(command=start_process)  

    def close_picker(picker):
        try:
            if picker._top_cal.winfo_ismapped():
                picker._top_cal.withdraw()
        except:
            pass

    def on_click(event):
        if event.widget not in (from_entry, to_entry):
            close_picker(from_entry)
            close_picker(to_entry)

    root.bind_all("<Button-1>", on_click)

    on_type_change()   # CTU là mode mặc định — hiện sẵn khung cấu hình của nó
    root.mainloop()

def validate_date(from_date, to_date, status_label, run_button): 
        if not from_date or not to_date:
            status_label.config(text="Please select both From and To dates!", fg="red")
            run_button.config(state="normal")
            return False

        # parse & validate order
        try:
            from_dt = datetime.strptime(from_date, "%d/%m/%Y")
            to_dt = datetime.strptime(to_date, "%d/%m/%Y")

            if from_dt > to_dt:
                status_label.config(text="From Date must be <= To Date!", fg="red")
                run_button.config(state="normal")
                return False
        except ValueError:
            status_label.config(text="Invalid date format! Use dd/mm/yyyy", fg="red")
            run_button.config(state="normal")
            return False
        
        return True  

def get_weeks_of_year():
    today = datetime.now()
    year_start = datetime(today.year, 1, 1)

    weeks = []
    current = year_start

    while current.year == today.year:
        week_num = current.isocalendar()[1]
        month_text = current.strftime("%b")
        label = f"W {week_num}/{month_text}"

        if label not in weeks:  # avoid duplicates
            weeks.append(label)

        current += timedelta(days=7)

    return weeks

def get_resource_path(filename):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, filename)
    return os.path.join(os.path.abspath("."), filename)

if __name__ == "__main__":
    run_app()