"""Hộp thoại Windows chọn nhiều thư mục. Tkinter không có, pywin32 không hỗ trợ IFileOpenDialog."""
import ctypes
import uuid
from ctypes import HRESULT, POINTER, WINFUNCTYPE, byref, c_uint32, c_void_p, c_wchar_p

CLSID_FileOpenDialog = "{DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7}"
IID_IFileOpenDialog = "{D57C7288-D4AD-4768-BE02-9D969532D960}"
FOS_PICKFOLDERS, FOS_FORCEFILESYSTEM, FOS_ALLOWMULTISELECT = 0x20, 0x40, 0x200
SIGDN_FILESYSPATH = 0x80058000
ERROR_CANCELLED = -2147023673  # HRESULT

# Vị trí hàm trong vtable, theo shobjidl_core.h
_release = WINFUNCTYPE(c_uint32)(2, "Release")
_show = WINFUNCTYPE(HRESULT, c_void_p)(3, "Show")
_set_options = WINFUNCTYPE(HRESULT, c_uint32)(9, "SetOptions")
_get_options = WINFUNCTYPE(HRESULT, POINTER(c_uint32))(10, "GetOptions")
_set_title = WINFUNCTYPE(HRESULT, c_wchar_p)(17, "SetTitle")
_get_results = WINFUNCTYPE(HRESULT, POINTER(c_void_p))(27, "GetResults")
_get_count = WINFUNCTYPE(HRESULT, POINTER(c_uint32))(7, "GetCount")
_get_item_at = WINFUNCTYPE(HRESULT, c_uint32, POINTER(c_void_p))(8, "GetItemAt")
_get_display_name = WINFUNCTYPE(HRESULT, c_uint32, POINTER(c_void_p))(5, "GetDisplayName")


def _guid(text):
    return uuid.UUID(text).bytes_le


def pick_folders(owner, title):
    """Trả về list đường dẫn, huỷ -> []. Gọi từ luồng riêng, không phải luồng Tk."""
    ole32 = ctypes.OleDLL("ole32")
    ole32.CoInitializeEx(None, 2)  # COINIT_APARTMENTTHREADED
    opened = []
    try:
        dialog = c_void_p()
        ole32.CoCreateInstance(_guid(CLSID_FileOpenDialog), None, 1,
                               _guid(IID_IFileOpenDialog), byref(dialog))
        opened.append(dialog)
        options = c_uint32()
        _get_options(dialog, byref(options))
        _set_options(dialog, options.value | FOS_PICKFOLDERS
                     | FOS_FORCEFILESYSTEM | FOS_ALLOWMULTISELECT)
        _set_title(dialog, title)
        try:
            _show(dialog, owner)
        except OSError as e:
            if e.winerror == ERROR_CANCELLED:
                return []
            raise

        items = c_void_p()
        _get_results(dialog, byref(items))
        opened.append(items)
        count = c_uint32()
        _get_count(items, byref(count))
        folders = []
        for i in range(count.value):
            item, name = c_void_p(), c_void_p()
            _get_item_at(items, i, byref(item))
            opened.append(item)
            _get_display_name(item, SIGDN_FILESYSPATH, byref(name))
            folders.append(ctypes.wstring_at(name.value))
            ctypes.windll.ole32.CoTaskMemFree(name)
        return folders
    finally:
        for pointer in reversed(opened):
            _release(pointer)
        ctypes.windll.ole32.CoUninitialize()
