"""Определение пути к рабочему столу пользователя.

На Windows папка "Рабочий стол" может быть переименована, перенесена (например,
синхронизирована с OneDrive) или иметь локализованное имя, поэтому простое
os.path.expanduser("~/Desktop") не всегда работает. Для надёжного определения
используется системный вызов SHGetKnownFolderPath (актуален для Windows 10/11).
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

# GUID папки FOLDERID_Desktop, см. документацию Microsoft KNOWNFOLDERID.
_FOLDERID_DESKTOP = "{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}"


def _get_windows_desktop() -> Path | None:
    try:
        import ctypes
        from ctypes import wintypes

        class GUID(ctypes.Structure):
            _fields_ = [
                ("Data1", ctypes.c_ulong),
                ("Data2", ctypes.c_ushort),
                ("Data3", ctypes.c_ushort),
                ("Data4", ctypes.c_ubyte * 8),
            ]

        import uuid

        guid = uuid.UUID(_FOLDERID_DESKTOP)
        folder_id = GUID()
        folder_id.Data1 = guid.time_low
        folder_id.Data2 = guid.time_mid
        folder_id.Data3 = guid.time_hi_version
        for i in range(8):
            folder_id.Data4[i] = guid.bytes[8 + i]

        buf = ctypes.c_wchar_p()
        result = ctypes.windll.shell32.SHGetKnownFolderPath(
            ctypes.byref(folder_id), 0, 0, ctypes.byref(buf)
        )
        if result == 0 and buf.value:
            path = Path(buf.value)
            ctypes.windll.ole32.CoTaskMemFree(buf)
            return path
    except Exception:
        return None
    return None


def get_desktop_dir() -> Path:
    """Возвращает путь к рабочему столу пользователя (кроссплатформенно)."""
    if sys.platform == "win32":
        path = _get_windows_desktop()
        if path is not None and path.exists():
            return path
    # Резервный вариант для Windows (если API недоступен) и для Linux/macOS
    # (используется при разработке и тестировании приложения).
    fallback = Path.home() / "Desktop"
    return fallback
