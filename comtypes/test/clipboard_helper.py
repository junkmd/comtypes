import contextlib
import threading
import time
from collections.abc import Iterator
from contextlib import contextmanager
from ctypes import HRESULT, POINTER, OleDLL, WinDLL, byref, c_int
from ctypes.wintypes import (
    BOOL,
    DWORD,
    HANDLE,
    HINSTANCE,
    HMENU,
    HWND,
    LPARAM,
    LPCWSTR,
    LPVOID,
    MSG,
    UINT,
    WPARAM,
)
from typing import Optional

import comtypes.client
from comtypes.messageloop import (
    DispatchMessage,
    TranslateMessage,
)

PM_NOREMOVE = 0x0000
PM_REMOVE = 0x0001
PM_NOYIELD = 0x0002

_user32 = WinDLL("user32")

_AddClipboardFormatListener = _user32.AddClipboardFormatListener
_AddClipboardFormatListener.restype = BOOL
_AddClipboardFormatListener.argtypes = [HWND]

_RemoveClipboardFormatListener = _user32.RemoveClipboardFormatListener
_RemoveClipboardFormatListener.restype = BOOL
_RemoveClipboardFormatListener.argtypes = [HWND]

_GetOpenClipboardWindow = _user32.GetOpenClipboardWindow
_GetOpenClipboardWindow.argtypes = []
_GetOpenClipboardWindow.restype = HWND

_RegisterClipboardFormatW = _user32.RegisterClipboardFormatW
_RegisterClipboardFormatW.argtypes = [LPCWSTR]
_RegisterClipboardFormatW.restype = UINT

_OpenClipboard = _user32.OpenClipboard
_OpenClipboard.argtypes = [HWND]
_OpenClipboard.restype = BOOL

_CloseClipboard = _user32.CloseClipboard
_CloseClipboard.argtypes = []
_CloseClipboard.restype = BOOL

_EmptyClipboard = _user32.EmptyClipboard
_EmptyClipboard.argtypes = []
_EmptyClipboard.restype = BOOL

_SetClipboardData = _user32.SetClipboardData
_SetClipboardData.argtypes = [UINT, HANDLE]
_SetClipboardData.restype = HANDLE

_CreateWindowExW = _user32.CreateWindowExW
_CreateWindowExW.argtypes = [
    DWORD,  # dwExStyle
    LPCWSTR,  # lpClassName
    LPCWSTR,  # lpWindowName
    DWORD,  # dwStyle
    c_int,  # x
    c_int,  # y
    c_int,  # nWidth
    c_int,  # nHeight
    HWND,  # hWndParent
    HMENU,  # hMenu
    HINSTANCE,  # hInstance
    LPVOID,  # lpParam
]
_CreateWindowExW.restype = HWND

_DestroyWindow = _user32.DestroyWindow
_DestroyWindow.argtypes = [HWND]
_DestroyWindow.restype = BOOL

_PeekMessage = _user32.PeekMessageW
_PeekMessage.argtypes = [POINTER(MSG), HWND, UINT, UINT, UINT]
_PeekMessage.restype = BOOL

_PostMessage = _user32.PostMessageW
_PostMessage.argtypes = [HWND, UINT, WPARAM, LPARAM]
_PostMessage.restype = BOOL

WM_CLIPBOARDUPDATE = 0x031D

_ole32 = OleDLL("ole32")

_OleFlushClipboard = _ole32.OleFlushClipboard
_OleFlushClipboard.argtypes = []
_OleFlushClipboard.restype = HRESULT


def _listen_on_clipboard_window(ready: threading.Event, stop: threading.Event) -> None:
    hwnd = _CreateWindowExW(0, "Static", "CBWatcher", 0, 0, 0, 0, 0, 0, 0, 0, 0)
    _AddClipboardFormatListener(hwnd)
    ready.set()
    try:
        msg = MSG()
        while not stop.is_set():
            if _PeekMessage(byref(msg), hwnd, 0, 0, PM_REMOVE):
                if msg.message == WM_CLIPBOARDUPDATE:
                    break
                TranslateMessage(byref(msg))
                DispatchMessage(byref(msg))
    finally:
        _RemoveClipboardFormatListener(hwnd)
        _DestroyWindow(hwnd)


@contextmanager
def _run_clipboard_listener(ready: threading.Event) -> Iterator[None]:
    stop = threading.Event()
    th = threading.Thread(
        target=_listen_on_clipboard_window,
        args=(ready, stop),
        daemon=True,
    )
    th.start()
    try:
        yield
    finally:
        stop.set()
        th.join()


@contextmanager
def watch_clipboard(*, timeout: float) -> Iterator[None]:
    ready = threading.Event()
    with _run_clipboard_listener(ready):
        ready.wait(timeout=timeout)
        yield  # ブロック内の処理 (EmptyClipboard等) を実行


def wait_for_clipboard_unlocked(timeout: float = 1.0) -> None:
    """Wait for the clipboard to be released by other windows."""
    start = time.time()
    while _GetOpenClipboardWindow() != 0:
        if time.time() - start > timeout:
            break
        # Process messages to allow other applications to finish their tasks
        # and release the clipboard.
        comtypes.client.PumpEvents(0.01)


@contextlib.contextmanager
def open_clipboard(hwnd: Optional[int] = None) -> Iterator[None]:
    """Context manager for opening and closing the clipboard."""
    _OpenClipboard(hwnd)
    try:
        yield
    finally:
        _CloseClipboard()
