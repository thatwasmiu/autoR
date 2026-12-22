import re
import sys
import os
from pathlib import Path
from datetime import datetime, timedelta, time
import tkinter as tk
from tkinter import messagebox, ttk, simpledialog
from tkcalendar import DateEntry
import threading
from collections import defaultdict

from modules import (
    write_daily_report,
    run_ctu_batch,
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
from modules.folder_dialog import pick_folders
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
    width = sum(len(text) for text, _ in rows[0])
    rows.append([("^" * width, "stem")])
    return rows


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
    report_type = tk.StringVar(value="daily")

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
    cake_art = tk.Text(root, font=("Consolas", 16),
                       width=sum(len(text) for text, _ in first[0]), height=len(first),
                       bd=0, highlightthickness=0, bg=root.cget("bg"), cursor="arrow")
    cake_art.tag_configure("candle", foreground="#4dabf7")
    cake_art.tag_configure("cake", foreground="#d6336c")
    cake_art.tag_configure("stem", foreground="#2f9e44")
    for i, color in enumerate(TULIP_COLORS):
        cake_art.tag_configure(f"tulip{i}", foreground=color)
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
        cake_art.pack(after=status_label, pady=10)
        if cake_state["after_id"] is None:
            animate_cake()

    def hide_cake():
        cake_art.pack_forget()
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

    # 🎂 Chỉ hiện vào ngày 11/10
    if (today.day, today.month) == (11, 10):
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
        if tree.identify_region(event.x, event.y) != "cell":
            return
        row_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        tree.selection_set(row_id)
        tree.focus(row_id)

        col_index = int(col_id.replace("#", "")) - 1
        if not (0 <= col_index < len(table_columns)):
            return
        value = tree.set(row_id, table_columns[col_index])
        root.clipboard_clear()
        root.clipboard_append(str(value))
        status_label.config(text=f"📋 Đã copy: {value}", fg="blue")

    tree.bind("<Button-1>", on_cell_click)

    # CTU print results table — hidden until a CTU batch finishes
    ctu_frame = tk.Frame(root)
    ctu_columns = ("excel", "pdf", "status")
    ctu_tree = ttk.Treeview(ctu_frame, columns=ctu_columns, show="headings", height=12)
    ctu_tree.heading("excel", text="Excel File")
    ctu_tree.heading("pdf", text="PDF File")
    ctu_tree.heading("status", text="Status")
    ctu_tree.column("excel", width=320, anchor="w")
    ctu_tree.column("pdf", width=320, anchor="w")
    ctu_tree.column("status", width=150, anchor="w")

    ctu_vsb = ttk.Scrollbar(ctu_frame, orient="vertical", command=ctu_tree.yview)
    ctu_tree.configure(yscrollcommand=ctu_vsb.set)
    ctu_tree.grid(row=0, column=0, sticky="nsew")
    ctu_vsb.grid(row=0, column=1, sticky="ns")
    ctu_frame.grid_rowconfigure(0, weight=1)
    ctu_frame.grid_columnconfigure(0, weight=1)

    ctu_row_data = {}

    def open_ctu_file(event):
        item = ctu_tree.identify_row(event.y)
        column = ctu_tree.identify_column(event.x)
        if not item:
            return
        data = ctu_row_data.get(item)
        if not data:
            return
        excel_path, pdf_path = data
        if column == "#1" and os.path.exists(excel_path):
            os.startfile(excel_path)
        elif column == "#2" and pdf_path and os.path.exists(pdf_path):
            os.startfile(pdf_path)

    ctu_tree.bind("<Double-Button-1>", open_ctu_file)

    def insert_ctu_row(excel_path, pdf_path, status):
        item_id = ctu_tree.insert(
            "", "end", values=(os.path.basename(excel_path), pdf_path, status)
        )
        ctu_row_data[item_id] = (excel_path, pdf_path)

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


    def add_table_rows(grouped):
        for method, items in grouped.items():
            for data in items:
                if data.get("declareCode") is None:
                    continue
                row = [
                    method.upper(),
                    data.get("nvlCode", ""),
                    data.get("declareCode", ""),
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
        ctu_tree.delete(*ctu_tree.get_children())
        ctu_row_data.clear()
        hs_frame.pack_forget()
        clear_hs_rows()

    def show_ctu_results():
        ctu_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def show_hs_results():
        hs_frame.pack(pady=6, padx=10, fill="both", expand=True)

    def start_process():
        folders = parse_folders(folder_entry.get())
        selected_type = report_type.get()

        missing = [str(f) for f in folders if not f.is_dir()]
        if missing:
            status_label.config(text=f"❌ Không tìm thấy thư mục: {', '.join(missing)}", fg="red")
        elif folders:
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
                        run_ctu_batch(folders, status_label, row_callback=insert_ctu_row)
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