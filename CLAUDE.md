# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

Windows-only automation tools for customs/logistics paperwork, mostly Tkinter GUIs. The folders are independent projects that do not import each other; some hold older copies of the same logic (daily report, CTU printing), so check which one a request means. UI text and many comments are Vietnamese.

- **`exportR/`** — the actively developed app, shipped to end users as **Poppico** through GitHub Releases. Most work happens here.
- **`autoR_app/`** (entry `app.py`) — "R-Chan", a spreadsheet-like GUI (`tksheet`) over SQLite, with its own copies of the daily, weekly and CTU code.
- **`ctu/`** — older standalone CTU Printer.
- **`webR/`** — Chrome MV3 extension that fills an Oracle ADF customs form. `spreadR/Code.gs` is an Apps Script that writes records to a Google Sheet.
- **`ggl/`** — Apps Script web app serving the HS code list that exportR syncs (deployment steps in `ggl/README.md`).
- **`autokhai/`**, **`checkUI/`** — pywinauto scripts and a control-tree inspector.
- **`outlook/`**, **`outlook-vba/`**, **`weekly/`** — small standalone scripts.

`README.md` (UTF-16) records which folder-name part, filename or Excel label each daily report field comes from.

## Commands

```powershell
# exportR: run from inside exportR/, resources are looked up relative to the current directory
cd exportR
pip install -r requirements.txt
python main.py
python test_updater.py     # plain asserts, prints PASS; also test_settings.py, test_so_dinh_danh.py, test_ctu.py, test_ctu_signs.py, test_ctu_pages.py, test_ctu_rows.py, test_excel.py
python build.py            # writes dist/Poppico.exe and dist/latest.json

# Other projects, from the repo root
python app.py              # R-Chan (also needs tksheet and pywin32, missing from requirements.txt)
python build_win.py        # builds R-Chan.exe
python ctu/main.py
python checkUI/check.py    # target app must already be running
```

There is no linter or test suite beyond the `exportR/test_*.py` scripts.

autokhai HTA launcher (build the internal exe first, the launcher bundles it):
```powershell
cd autokhai/hta
pyinstaller --onefile autokhai_internal.py
pyinstaller --onefile --add-binary ".\dist\autokhai_internal.exe;." autokhai_launcher.py
```

## Releasing Poppico

Raise `VERSION` in `exportR/version.py`, commit and push `main`, then push a matching tag (`v2.4` for `"2.4"`). `.github/workflows/release-poppico.yml` rejects a mismatched tag, then builds and publishes `Poppico.exe` and `latest.json`.

- Pushing a `v*` tag ships to users: the app checks once at startup and offers the update.
- `updater.py` downloads from `releases/latest/download/`, not `api.github.com`, whose 60 calls/hour per IP limit was hit from a shared office network. The repo's *latest* release must therefore always be Poppico; do not publish releases of other tools here.
- The asset name `Poppico.exe` is hardcoded into installed copies through `APP_NAME`; changing it breaks their updates.
- New dependencies must go in `exportR/requirements.txt`, which CI installs from. Pillow is listed because openpyxl silently drops images from saved workbooks without it.

## exportR architecture

`main.py` holds the whole GUI inside `run_app()` as nested functions. The user picks one or more folders (stored in the entry joined by ` | `) and a mode; `start_process()` runs it on a daemon thread. New code should touch widgets from threads through `root.after(0, ...)`.

- **Daily** — each selected folder is a day folder whose subfolders are shipments. `daily_invoice.get_data()` reads the workbooks in one shipment using the `patterns` table (keyword, regex, filename patterns, sheets) through `modules/excel.py:find_values`. Export writes one `BC_*.xlsx` per day folder. Folders are never renamed: that used to fail with "Access is denied" under OneDrive.
- **HS Check** — `hs_code_check.py` highlights matching codes in column E of `CARGOES_LIST*` files, in place. Codes come from the Google Sheet cache in `%LOCALAPPDATA%\exportR`, else `resources/hs_code.json`.
- **CTU** — `modules/ctu.py` prints workbooks matching a filename keyword. Each print config yields one PDF: `In Full` gives `CIPL.pdf`, others are comma-separated sheet names; their pages are copied from an earlier PDF of the same run unless a sheet is not exactly one page or shows page numbers (`python test_ctu_pages.py`). Existing PDFs are never overwritten, but numbered `(1)`, `(2)`. `modules/attach.py` appends PDF/Word/Excel files, always rebuilding from the first `base_pages` pages so re-attaching replaces earlier attachments.

Before a sheet is exported, `ctu.py` hides the `Dimension` column, removes pasted screenshots (wider than both 40% of the table and 9 cm, so stamps and signatures survive), widens clipped columns, grows rows too short for their wrapped text (`python test_ctu_rows.py`) and shrinks the print area to the content. Removed pictures must stay visible to the user as a warning in the results table. So must sheets with missing signatures (`NO_PICTURE`): every company text from the CTU form that appears in a signing spot (the cell below is empty; in the Seller/Buyer header it holds an address) requires one printed picture, and every non-empty sheet at least one; `python test_ctu.py` covers this with real Excel. If the user chose signature images in the CTU form (`modules/signs.py`), the missing ones are added below the configured text, at its lowest occurrence with empty cells underneath, and the row still warns (`SIGN_ADDED`); `python test_ctu_signs.py`. Images live only in `%LOCALAPPDATA%\exportR\signs`: never commit or bundle a real stamp, this repo and the exe are public.

- **Số định danh** — `modules/so_dinh_danh.py` issues customs numbers on `pus.customs.gov.vn` by sending its ADF POSTs. The user can type the account in the app, which only fills the login form (never log the password; it is saved only if the user ticks "Nhớ mật khẩu", encrypted by `settings.py:set_secret`), and does the captcha in a private Chrome window, or Edge when Chrome is missing or cannot be controlled, driven over a pipe (`modules/browser.py`). Each number is posted to the user's Google Sheet Apps Script (webR's payload); only one that could not be sent stays as an Excel file in `%LOCALAPPDATA%\exportR\so_dinh_danh`. Tests must never use the default script URL, it is the live sheet. Each `pt1:cb3` request creates a real number: never retry it, and never send it from the page, because the browser silently re-sends a POST when the connection drops. `python test_so_dinh_danh.py` covers this against a fake site (add `Chrome` or `Edge` to pick the browser).

User settings live in `%LOCALAPPDATA%\exportR\settings.json` (`modules/settings.py`). Tests that drive the GUI should point `LOCALAPPDATA` elsewhere.

### Constraints that have caused bugs

Users work in OneDrive-synced folders on files saved from Outlook.

- **Never open a user's file directly in Excel/Word.** Copy it to a temp folder and work there: AutoSave can write changes back to the source, sync locks files, and Outlook's mark triggers Protected View.
- Wrap copies and writes in user folders with `modules/files.py:retry_locked`.
- Start Office with `modules/office.py:office_app`. It initialises COM on the calling thread, uses a private instance, disables macros and always quits.
- Read cells with `Value2`, not `Value`: dates returned by `Value` need `win32timezone`, which PyInstaller does not bundle.
- Every COM call is slow. Query whole ranges, rows or columns instead of single cells, and touch `PageSetup` as little as possible.
- Use `modules/folder_dialog.py` (ctypes) for multi-folder picking; pywin32 does not expose `IFileOpenDialog`. It must run off the Tk thread.
- Missing-module and COM-threading errors often appear only in the packaged exe, so check COM or dependency changes in a PyInstaller build, not just from source.
- The exe writes no log file (`log_config.py`), so errors must be shown in the UI. Running from source writes `exportR/exportR.log`, which is git-ignored because it holds customer file paths and this repo is public.

## Other projects

- **autokhai** — prototypes for giving a pywinauto action to users without Python. `hta/` is the production pattern: the launcher exe writes an `.hta` to `%TEMP%`, opens it with `mshta.exe`, and its button runs the bundled internal exe. Scripts use `backend="uia"` and connect by `title_re`; use `checkUI/check.py` to find `auto_id` and `control_type` values.
- **ctu/main.py** — prints every sheet of files starting with `合同_发票_箱单` to one `CIPL.pdf`. It has none of the exportR fixes above.
- **webR** — `popup.js` stores settings in `chrome.storage.local` and injects `script.js` into the active tab.
