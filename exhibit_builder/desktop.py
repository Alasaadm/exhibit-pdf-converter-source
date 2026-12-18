"""Windows touches for the window: sharp text, the app icon, taskbar progress and a finished notice.

Everything here is optional. Each call does nothing when Windows does not offer it.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import os
from pathlib import Path

from .runtime import is_packaged


ASSETS = Path(__file__).resolve().parent / "assets"
APP_ICON = ASSETS / "app.ico"
APP_LOGO = ASSETS / "app.png"
APP_ID = "ExhibitPDFConverter.App"


def sharpen_text() -> None:
    """Ask Windows for crisp text on high-resolution screens. Call before the first window opens."""
    if os.name != "nt":
        return
    # A Store package already has an identity; replacing it would break pinning to the taskbar.
    if not is_packaged():
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except (AttributeError, OSError):
            pass
    for attempt in (lambda: ctypes.windll.shcore.SetProcessDpiAwareness(1),
                    lambda: ctypes.windll.user32.SetProcessDPIAware()):
        try:
            attempt()
            return
        except (AttributeError, OSError):
            continue


class _GUID(ctypes.Structure):
    _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD), ("Data3", wintypes.WORD),
                ("Data4", ctypes.c_ubyte * 8)]

    def __init__(self, text: str) -> None:
        super().__init__()
        ctypes.oledll.ole32.CLSIDFromString(text, ctypes.byref(self))


class _NotifyIconData(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD), ("hWnd", wintypes.HWND), ("uID", wintypes.UINT),
        ("uFlags", wintypes.UINT), ("uCallbackMessage", wintypes.UINT), ("hIcon", wintypes.HICON),
        ("szTip", wintypes.WCHAR * 128), ("dwState", wintypes.DWORD), ("dwStateMask", wintypes.DWORD),
        ("szInfo", wintypes.WCHAR * 256), ("uVersion", wintypes.UINT), ("szInfoTitle", wintypes.WCHAR * 64),
        ("dwInfoFlags", wintypes.DWORD), ("guidItem", _GUID), ("hBalloonIcon", wintypes.HICON),
    ]


class _FlashInfo(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("hwnd", wintypes.HWND), ("dwFlags", wintypes.DWORD),
                ("uCount", wintypes.UINT), ("dwTimeout", wintypes.DWORD)]


def _notify_icon():
    shell = ctypes.windll.shell32.Shell_NotifyIconW
    shell.argtypes = [wintypes.DWORD, ctypes.c_void_p]
    shell.restype = wintypes.BOOL
    return shell


class Desktop:
    """Taskbar progress and a quiet notice when a long conversion finishes in the background."""

    NORMAL, ERROR, NONE = 2, 4, 0

    def __init__(self, root) -> None:
        self.root = root
        self._taskbar = None
        self._icon_shown = False
        self._icon_handle = None

    def _window(self) -> int | None:
        try:
            return int(self.root.wm_frame(), 16)
        except Exception:
            return None

    def _taskbar_list(self):
        if self._taskbar is None and os.name == "nt":
            try:
                ctypes.windll.ole32.CoInitialize(None)
                pointer = ctypes.c_void_p()
                ctypes.oledll.ole32.CoCreateInstance(
                    ctypes.byref(_GUID("{56FDF344-FD6D-11d0-958A-006097C9A090}")), None, 1,
                    ctypes.byref(_GUID("{EA1AFB91-9E28-4B86-90E9-9E9F8A5EEFAF}")), ctypes.byref(pointer))
                self._call(pointer, 3)
                self._taskbar = pointer
            except OSError:
                self._taskbar = False
        return self._taskbar or None

    @staticmethod
    def _call(pointer, index: int, *args) -> None:
        table = ctypes.cast(pointer, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        kinds = [ctypes.c_void_p] + [type(arg) for arg in args]
        function = ctypes.WINFUNCTYPE(ctypes.HRESULT, *kinds)(table[index])
        function(pointer, *args)

    def progress(self, done: int, total: int, failed: bool = False) -> None:
        """Fill the taskbar button. total 0 clears it."""
        taskbar, window = self._taskbar_list(), self._window()
        if not taskbar or not window:
            return
        try:
            if total <= 0:
                self._call(taskbar, 10, wintypes.HWND(window), ctypes.c_int(self.NONE))
                return
            self._call(taskbar, 10, wintypes.HWND(window), ctypes.c_int(self.ERROR if failed else self.NORMAL))
            self._call(taskbar, 9, wintypes.HWND(window), ctypes.c_ulonglong(done), ctypes.c_ulonglong(total))
        except OSError:
            pass

    def in_background(self) -> bool:
        window = self._window()
        if os.name != "nt" or not window:
            return False
        try:
            return ctypes.windll.user32.GetForegroundWindow() != window
        except OSError:
            return False

    def notify(self, title: str, message: str) -> None:
        """Show a Windows notice and flash the taskbar button, but only while another window is in front."""
        window = self._window()
        if not window or not self.in_background():
            return
        try:
            flash = _FlashInfo(ctypes.sizeof(_FlashInfo), window, 2 | 12, 0, 0)
            ctypes.windll.user32.FlashWindowEx(ctypes.byref(flash))
        except OSError:
            pass
        try:
            if self._icon_handle is None and APP_ICON.is_file():
                load = ctypes.windll.user32.LoadImageW
                load.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int,
                                 ctypes.c_int, wintypes.UINT]
                load.restype = wintypes.HANDLE
                self._icon_handle = load(None, str(APP_ICON), 1, 0, 0, 0x10 | 0x40)
            data = _NotifyIconData()
            data.cbSize = ctypes.sizeof(_NotifyIconData)
            data.hWnd, data.uID = window, 1
            data.uFlags = 0x2 | 0x4 | 0x10
            data.hIcon = self._icon_handle
            data.szTip = "Exhibit PDF Converter"
            data.szInfoTitle, data.szInfo = title[:63], message[:255]
            # An information notice without sound. Windows shows the app's icon beside it.
            data.dwInfoFlags = 0x1 | 0x10
            if _notify_icon()(1 if self._icon_shown else 0, ctypes.byref(data)):
                self._icon_shown = True
                self.root.after(15000, self.clear_notice)
        except (OSError, ValueError):
            pass

    def clear_notice(self) -> None:
        if not self._icon_shown:
            return
        window = self._window()
        data = _NotifyIconData()
        data.cbSize = ctypes.sizeof(_NotifyIconData)
        data.hWnd, data.uID = window or 0, 1
        try:
            _notify_icon()(2, ctypes.byref(data))
        except OSError:
            pass
        self._icon_shown = False
