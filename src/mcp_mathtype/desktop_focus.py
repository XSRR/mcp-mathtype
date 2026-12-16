"""Bounded foreground recovery for an already identified task window."""
import ctypes as c
from ctypes import wintypes as w
import time

from . import ui_paste as ui

U = ui.user32
U.SetWindowPos.argtypes = [w.HWND, w.HWND, c.c_int, c.c_int, c.c_int, c.c_int, w.UINT]
U.SendMessageTimeoutW.argtypes = [w.HWND, w.UINT, w.WPARAM, w.LPARAM, w.UINT,
                                  w.UINT, c.POINTER(c.c_size_t)]
U.SetThreadDpiAwarenessContext.restype = c.c_void_p
U.WindowFromPoint.argtypes = [w.POINT]
U.WindowFromPoint.restype = w.HWND
U.GetAncestor.argtypes = [w.HWND, w.UINT]
U.GetAncestor.restype = w.HWND


def idle_buttons():
    return not any(U.GetAsyncKeyState(k) & 0x8000 for k in (1, 2, 4, 16, 17, 18, 91, 92))


def under_pointer(point, hwnd):
    return U.GetAncestor(U.WindowFromPoint(point), 2) == hwnd


def _caption(hwnd, point):
    # Only a genuine non-client title bar, never a ribbon control or document.
    if not under_pointer(point, hwnd):
        return False
    hit = c.c_size_t()
    xy = ((point.y & 65535) << 16) | (point.x & 65535)
    return bool(U.SendMessageTimeoutW(hwnd, 0x84, 0, xy, 0x22, 150, c.byref(hit))
                and hit.value == 2)  # WM_NCHITTEST, HTCAPTION


def _caption_focus(hwnd, verify):
    """When Windows denied foreground, use one verified title click and undo z-order."""
    old = U.SetThreadDpiAwarenessContext(c.c_void_p(-4))
    raised = False
    saved = w.POINT()
    try:
        verify()
        if not idle_buttons() or not U.GetCursorPos(c.byref(saved)):
            return
        if not U.GetWindowLongW(hwnd, -20) & 8:
            raised = bool(U.SetWindowPos(hwnd, -1, 0, 0, 0, 0, 0x13))
            if not raised:
                return
        time.sleep(.10)
        rect = w.RECT()
        if not U.GetWindowRect(hwnd, c.byref(rect)):
            return
        dpi = U.GetDpiForWindow(hwnd) or 96
        y = rect.top + round(16 * dpi / 96)
        for frac in (.50, .70, .30, .76, .20):
            pt = w.POINT(round(rect.left + (rect.right-rect.left)*frac), y)
            if not _caption(hwnd, pt):
                continue
            verify()
            now = w.POINT()
            if (not U.GetCursorPos(c.byref(now)) or (now.x, now.y) != (saved.x, saved.y)
                    or not idle_buttons() or not U.SetCursorPos(pt.x, pt.y)):
                return
            try:
                time.sleep(.04)
                verify()
                if (_caption(hwnd, pt) and idle_buttons() and U.GetCursorPos(c.byref(now))
                        and (now.x, now.y) == (pt.x, pt.y)):
                    U.mouse_event(2, 0, 0, 0, 0)
                    U.mouse_event(4, 0, 0, 0, 0)
            finally:
                if U.GetCursorPos(c.byref(now)) and (now.x, now.y) == (pt.x, pt.y):
                    U.SetCursorPos(saved.x, saved.y)
            return
    finally:
        if raised and U.IsWindow(hwnd):
            U.SetWindowPos(hwnd, -2, 0, 0, 0, 0, 0x13)
        if old:
            U.SetThreadDpiAwarenessContext(c.c_void_p(old))


def activate(hwnd, identity):
    """Return the method used. Never treat a request to focus as proof of focus."""
    def verify():
        if not identity() or not U.IsWindowVisible(hwnd) or not U.IsWindowEnabled(hwnd):
            raise RuntimeError('Task window changed, hidden or blocked by a dialog')

    for method in ('already', 'foreground', 'caption'):
        verify()
        if method == 'foreground':
            if U.IsIconic(hwnd):
                U.ShowWindowAsync(hwnd, 9)
            U.SetForegroundWindow(hwnd)
        elif method == 'caption':
            _caption_focus(hwnd, verify)
        for _ in range(2 if method == 'already' else 6):
            if U.GetForegroundWindow() == hwnd and not U.IsIconic(hwnd):
                time.sleep(.09)
                verify()
                if U.GetForegroundWindow() == hwnd and idle_buttons():
                    return method
            time.sleep(.075)
    raise RuntimeError('Cannot obtain stable foreground for the task window; input cancelled')
