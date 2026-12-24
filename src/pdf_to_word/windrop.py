"""File drag and drop for a Tk window on Windows, using only system DLLs.

Tk has no built-in file drop, and the usual add-on (tkdnd) is an unsigned DLL that
Application Control may block. Here the window's procedure is wrapped with ctypes
to catch WM_DROPFILES, which needs nothing beyond user32 and shell32.
"""

from __future__ import annotations

import logging
import sys
from typing import Callable

log = logging.getLogger(__name__)

WM_DROPFILES = 0x0233
GWLP_WNDPROC = -4
_keep_alive: list = []  # window procedures must outlive their windows


def enable_file_drop(root, on_drop: Callable[[list], None]) -> bool:
    """Call ``on_drop([paths])`` when files are dropped on ``root``. False if unsupported.

    ``on_drop`` runs inside the window procedure: it must not call Tk, only queue the paths.
    """
    if not sys.platform.startswith("win"):
        return False
    try:
        _install(root, on_drop)
        return True
    except Exception as exc:
        log.debug("Drag and drop unavailable: %s", exc, exc_info=True)
        return False


def _install(root, on_drop: Callable[[list], None]) -> None:
    import ctypes
    from ctypes import wintypes as wt

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    proc_type = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)

    # The ...PtrW names only exist in 64-bit user32.
    suffix = "PtrW" if ctypes.sizeof(ctypes.c_void_p) == 8 else "W"
    get_long = getattr(user32, "GetWindowLong" + suffix)
    get_long.argtypes, get_long.restype = [wt.HWND, ctypes.c_int], ctypes.c_void_p
    set_long = getattr(user32, "SetWindowLong" + suffix)
    set_long.argtypes, set_long.restype = [wt.HWND, ctypes.c_int, ctypes.c_void_p], ctypes.c_void_p
    user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
    user32.CallWindowProcW.restype = ctypes.c_ssize_t
    shell32.DragAcceptFiles.argtypes = [wt.HWND, wt.BOOL]
    shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wt.UINT, wt.LPWSTR, wt.UINT]
    shell32.DragQueryFileW.restype = wt.UINT
    shell32.DragFinish.argtypes = [ctypes.c_void_p]

    root.update_idletasks()
    hwnd = int(root.wm_frame(), 16)  # the top-level frame; drops on child widgets go up to it
    previous = get_long(hwnd, GWLP_WNDPROC)
    if not previous:
        raise ctypes.WinError(ctypes.get_last_error())

    def read_drop(handle: int) -> list:
        try:
            paths = []
            for i in range(shell32.DragQueryFileW(handle, 0xFFFFFFFF, None, 0)):
                size = shell32.DragQueryFileW(handle, i, None, 0) + 1
                buf = ctypes.create_unicode_buffer(size)
                shell32.DragQueryFileW(handle, i, buf, size)
                paths.append(buf.value)
            return paths
        finally:
            shell32.DragFinish(handle)

    def window_proc(h, message, wparam, lparam):
        if message == WM_DROPFILES:
            try:
                on_drop(read_drop(wparam))
            except Exception:  # an exception must never reach the Windows message loop
                log.exception("Could not read dropped files")
            return 0
        return user32.CallWindowProcW(previous, h, message, wparam, lparam)

    callback = proc_type(window_proc)
    _keep_alive.append(callback)
    if not set_long(hwnd, GWLP_WNDPROC, ctypes.cast(callback, ctypes.c_void_p)):
        raise ctypes.WinError(ctypes.get_last_error())
    shell32.DragAcceptFiles(hwnd, True)
