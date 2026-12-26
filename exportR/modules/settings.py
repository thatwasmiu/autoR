"""Cấu hình người dùng, lưu lại giữa các lần mở app.

Ghi vào %LOCALAPPDATA%/exportR/settings.json — đúng file mà hs_code.py đang
dùng cho URL Google Sheet, nên mọi cấu hình của app nằm chung một chỗ.
"""
import base64
import json
import os
from pathlib import Path

import pywintypes
import win32crypt

APP_DIR = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "exportR"
SETTINGS_FILE = APP_DIR / "settings.json"


def load_settings():
    """Toàn bộ cấu hình đã lưu. File hỏng hoặc chưa có thì coi như rỗng."""
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def get_setting(key, default=None):
    value = load_settings().get(key)
    return default if value is None else value


def set_setting(key, value):
    """Ghi 1 key. value=None thì xoá key — dùng cho nút '↺ Mặc định'."""
    settings = load_settings()
    if value is None:
        settings.pop(key, None)
    else:
        settings[key] = value
    APP_DIR.mkdir(parents=True, exist_ok=True)
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(settings, f, ensure_ascii=False, indent=2)


def set_secret(key, text):
    """Như set_setting nhưng Windows mã hoá (DPAPI): chỉ tài khoản Windows này trên máy này đọc được."""
    encrypted = win32crypt.CryptProtectData(text.encode("utf-8"), None, None, None, None, 0) if text else None
    set_setting(key, encrypted and base64.b64encode(encrypted).decode())


def get_secret(key):
    """Chuỗi rỗng nếu chưa lưu, file hỏng hoặc được chép từ máy khác."""
    try:
        encrypted = base64.b64decode(get_setting(key, ""))
        return win32crypt.CryptUnprotectData(encrypted, None, None, None, 0)[1].decode("utf-8") if encrypted else ""
    except (ValueError, TypeError, pywintypes.error):
        return ""
