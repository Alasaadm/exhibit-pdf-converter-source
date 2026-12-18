"""Paths and Windows DLL handling for the installed converter."""

from contextlib import contextmanager
import ctypes
import os
from pathlib import Path
import sys
from threading import Lock


_DLL_LOCK = Lock()


def installed_programs() -> Path | None:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return None


def is_packaged() -> bool:
    """Is the app running from a Microsoft Store (MSIX) package?"""
    if os.name != "nt":
        return False
    length = ctypes.c_uint32(0)
    # APPMODEL_ERROR_NO_PACKAGE (15700) means an ordinary installed or source copy.
    return ctypes.windll.kernel32.GetCurrentPackageFullName(ctypes.byref(length), None) != 15700


@contextmanager
def external_programs():
    """Keep the frozen Python's DLL directory out of native child processes."""
    bundled = getattr(sys, "_MEIPASS", None)
    if os.name != "nt" or bundled is None:
        yield
        return

    with _DLL_LOCK:
        kernel = ctypes.windll.kernel32
        kernel.SetDllDirectoryW(None)
        try:
            yield
        finally:
            kernel.SetDllDirectoryW(ctypes.c_wchar_p(bundled))
