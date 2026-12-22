"""Đổi lỗi kỹ thuật (WinError, COM) thành câu tiếng Việt đọc được trên UI."""
from pathlib import Path

from .files import FileLockedError

# WinError hay gặp khi file đích đang được mở ở chương trình khác
SHARING_VIOLATION = 32
LOCK_VIOLATION = 33
ACCESS_DENIED = 5

_LOCKED_HINTS = (
    "being used by another process",
    "đang được sử dụng",
    "sharing violation",
    "access is denied",
    "permission denied",
)


def _com_description(exc):
    """Lấy phần mô tả trong pywintypes.com_error nếu có."""
    excepinfo = getattr(exc, "excepinfo", None)
    if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
        return str(excepinfo[2]).strip()
    strerror = getattr(exc, "strerror", None)
    return str(strerror).strip() if strerror else ""


def is_locked_error(exc):
    """True nếu lỗi là do file đang bị mở/khoá ở chương trình khác."""
    winerror = getattr(exc, "winerror", None)
    if winerror in (SHARING_VIOLATION, LOCK_VIOLATION, ACCESS_DENIED):
        return True
    haystack = f"{exc} {_com_description(exc)}".lower()
    return any(hint in haystack for hint in _LOCKED_HINTS)


def describe_error(exc, path=None):
    """Câu mô tả ngắn, tiếng Việt, đủ để người dùng biết phải làm gì."""
    if isinstance(exc, FileLockedError):
        return str(exc)

    name = Path(path).name if path else "File"

    if is_locked_error(exc):
        return (f"{name} đang mở ở chương trình khác (trình đọc PDF/Excel) "
                f"— đóng file đó rồi thử lại")

    if isinstance(exc, FileNotFoundError):
        return f"Không tìm thấy {name}"

    if isinstance(exc, PermissionError):
        return f"Không có quyền ghi {name}"

    detail = _com_description(exc) or str(exc)
    return detail or exc.__class__.__name__
