"""v1.2 剪贴板辅助：读取资源管理器 Ctrl+C 复制的文件 / 文件夹列表（Windows CF_HDROP）。

不依赖 Tk。读取顺序：
1. pywin32 ``win32clipboard``（已安装且可用时）；
2. ctypes + shell32 ``DragQueryFileW``（pywin32 不可用 / 读取失败时）。
统一返回 ``list[str]``（没有文件或后端都不可用时返回 []），任何异常都不外抛。
只读剪贴板，不修改系统剪贴板。
"""
from __future__ import annotations

import os
import time

CF_HDROP = 15


def _normalize_paths(raw) -> list[str]:
    """去掉空白与包裹引号，按（Windows 不区分大小写的）路径去重并保留首次出现顺序。"""
    out: list[str] = []
    seen: set[str] = set()
    for value in raw or []:
        s = str(value or "").strip()
        if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
            s = s[1:-1].strip()
        if not s:
            continue
        try:
            key = os.path.normcase(os.path.normpath(s))
        except Exception:  # noqa: BLE001
            key = s
        if key in seen:
            continue
        seen.add(key)
        out.append(s)
    return out


def _read_with_win32clipboard():
    """pywin32 读取 CF_HDROP：成功返回 list，剪贴板里没有文件返回 []，失败/不可用返回 None。"""
    if os.name != "nt":
        return None
    try:
        import win32clipboard  # type: ignore
    except Exception:  # noqa: BLE001
        return None
    opened = False
    for _ in range(3):
        try:
            win32clipboard.OpenClipboard()
            opened = True
            break
        except Exception:  # noqa: BLE001
            time.sleep(0.02)
    if not opened:
        return None
    try:
        if not win32clipboard.IsClipboardFormatAvailable(CF_HDROP):
            return []
        data = win32clipboard.GetClipboardData(CF_HDROP)
    except Exception:  # noqa: BLE001
        return None
    finally:
        try:
            win32clipboard.CloseClipboard()
        except Exception:  # noqa: BLE001
            pass
    if data is None:
        return []
    if isinstance(data, str):
        return [data]
    try:
        return [str(x) for x in data if str(x or "").strip()]
    except TypeError:
        text = str(data or "").strip()
        return [text] if text else []


def _read_with_ctypes():
    """ctypes + shell32.DragQueryFileW 读取 CF_HDROP；失败/不可用返回 None，没有文件返回 []。"""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes
    except Exception:  # noqa: BLE001
        return None
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    except Exception:  # noqa: BLE001
        return None
    try:
        user32.OpenClipboard.argtypes = [wintypes.HWND]
        user32.OpenClipboard.restype = wintypes.BOOL
        user32.CloseClipboard.argtypes = []
        user32.CloseClipboard.restype = wintypes.BOOL
        user32.IsClipboardFormatAvailable.argtypes = [wintypes.UINT]
        user32.IsClipboardFormatAvailable.restype = wintypes.BOOL
        user32.GetClipboardData.argtypes = [wintypes.UINT]
        user32.GetClipboardData.restype = wintypes.HANDLE
        shell32.DragQueryFileW.argtypes = [
            wintypes.HANDLE,
            wintypes.UINT,
            wintypes.LPWSTR,
            wintypes.UINT,
        ]
        shell32.DragQueryFileW.restype = wintypes.UINT
    except Exception:  # noqa: BLE001
        return None
    opened = False
    for _ in range(3):
        try:
            if user32.OpenClipboard(None):
                opened = True
                break
        except Exception:  # noqa: BLE001
            pass
        time.sleep(0.02)
    if not opened:
        return None
    try:
        if not user32.IsClipboardFormatAvailable(CF_HDROP):
            return []
        handle = user32.GetClipboardData(CF_HDROP)
        if not handle:
            return []
        count = int(shell32.DragQueryFileW(handle, 0xFFFFFFFF, None, 0))
        if count <= 0:
            return []
        result: list[str] = []
        for index in range(count):
            length = int(shell32.DragQueryFileW(handle, index, None, 0))
            if length <= 0:
                continue
            buf = ctypes.create_unicode_buffer(length + 1)
            copied = int(shell32.DragQueryFileW(handle, index, buf, length + 1))
            if copied > 0 and buf.value:
                result.append(buf.value)
        return result
    finally:
        try:
            user32.CloseClipboard()
        except Exception:  # noqa: BLE001
            pass


def read_clipboard_files() -> list[str]:
    """读取剪贴板里的文件 / 文件夹路径列表（CF_HDROP）。

    - 剪贴板有文件：返回路径列表（可能含不存在的路径，由调用方判断并提示）
    - 剪贴板是文本 / 空 / 非 Windows / 后端全部失败：返回 []
    - 任何异常都被吞掉，绝不抛出 / 不弹窗 / 不改剪贴板
    """
    for reader in (_read_with_win32clipboard, _read_with_ctypes):
        try:
            result = reader()
        except Exception:  # noqa: BLE001
            result = None
        if result is not None:
            return _normalize_paths(result)
    return []
