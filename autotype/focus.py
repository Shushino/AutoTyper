"""Foreground-process guard for keyboard injection into Word."""

from __future__ import annotations

import ctypes
import os
from ctypes import wintypes as w
from functools import lru_cache


@lru_cache(maxsize=1)
def _apis():
    user = ctypes.WinDLL("user32", use_last_error=True)
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    user.GetForegroundWindow.argtypes = []
    user.GetForegroundWindow.restype = w.HWND
    user.GetWindowThreadProcessId.argtypes = [w.HWND, w.LPDWORD]
    user.GetWindowThreadProcessId.restype = w.DWORD
    kernel.OpenProcess.argtypes = [w.DWORD, w.BOOL, w.DWORD]
    kernel.OpenProcess.restype = w.HANDLE
    kernel.QueryFullProcessImageNameW.argtypes = [w.HANDLE, w.DWORD, w.LPWSTR, w.LPDWORD]
    kernel.QueryFullProcessImageNameW.restype = w.BOOL
    kernel.CloseHandle.argtypes = [w.HANDLE]
    kernel.CloseHandle.restype = w.BOOL
    return user, kernel


class KeyboardGuard:
    owner = None

    def check(self):
        user, _ = _apis()
        hwnd = user.GetForegroundWindow()
        pid = w.DWORD()
        if not hwnd or not user.GetWindowThreadProcessId(hwnd, ctypes.byref(pid)) or not pid.value:
            raise FocusError("Cannot identify the foreground window. Typing stopped.")
        if self.owner is None:
            self.owner = hwnd, pid.value
        elif self.owner != (hwnd, pid.value):
            raise FocusError("The foreground window changed. Typing stopped.")



class FocusError(RuntimeError):
    pass


class WordFocusGuard:
    def __init__(self, is_word_foreground=None) -> None:
        self._is_word_foreground = is_word_foreground or _is_word_foreground

    def ensure_word_foreground(self) -> None:
        if not self._is_word_foreground():
            raise FocusError("Microsoft Word is no longer the foreground application; hybrid typing stopped before the next segment.")


def _is_word_foreground() -> bool:
    if os.name != "nt":
        return False
    user32, kernel32 = _apis()
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return False
    process_id = ctypes.c_ulong()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(process_id))
    if not process_id.value:
        return False
    handle = kernel32.OpenProcess(0x1000, False, process_id.value)
    if not handle:
        return False
    try:
        size = ctypes.c_ulong(32768)
        buffer = ctypes.create_unicode_buffer(size.value)
        if not kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
            return False
        return buffer.value.lower().endswith("\\winword.exe")
    finally:
        kernel32.CloseHandle(handle)
