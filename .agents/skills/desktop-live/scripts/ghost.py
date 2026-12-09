# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""The agent's own pointer: a blue arrow drawn on top of the screen, separate
from the user's mouse. It glides to the control the agent acts on and shows a
ring where it "clicks", so viewers can follow along while the user keeps their
own mouse. Click-through, never takes the focus, gone when the command ends.

Standard library only (ctypes). The last position is kept in a small file in
%TEMP%, so the next command's glide starts where this one ended.
"""
from __future__ import annotations

import ctypes
import json
import os
import tempfile
import time
from ctypes import wintypes

user32 = ctypes.WinDLL("user32", use_last_error=True)
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

user32.DefWindowProcW.restype = ctypes.c_ssize_t
user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.CreateWindowExW.restype = wintypes.HWND
user32.CreateWindowExW.argtypes = [wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
                                   ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                   wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID]
user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, wintypes.UINT]
user32.SetWindowRgn.argtypes = [wintypes.HWND, wintypes.HRGN, wintypes.BOOL]
user32.SetLayeredWindowAttributes.argtypes = [wintypes.HWND, wintypes.COLORREF, wintypes.BYTE, wintypes.DWORD]
user32.DestroyWindow.argtypes = [wintypes.HWND]
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
gdi32.CreatePolygonRgn.restype = wintypes.HRGN
gdi32.CreatePolygonRgn.argtypes = [ctypes.POINTER(wintypes.POINT), ctypes.c_int, ctypes.c_int]
gdi32.CreateEllipticRgn.restype = wintypes.HRGN
gdi32.CreateEllipticRgn.argtypes = [ctypes.c_int] * 4
gdi32.CombineRgn.argtypes = [wintypes.HRGN, wintypes.HRGN, wintypes.HRGN, ctypes.c_int]
gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
gdi32.CreateSolidBrush.restype = wintypes.HBRUSH
gdi32.CreateSolidBrush.argtypes = [wintypes.COLORREF]
kernel32.GetModuleHandleW.restype = wintypes.HMODULE

EX_STYLE = 0x00080000 | 0x00000020 | 0x00000008 | 0x00000080 | 0x08000000  # layered, transparent, topmost, toolwindow, noactivate
WS_POPUP = 0x80000000
HWND_TOPMOST = wintypes.HWND(-1)
SWP_NOACTIVATE, SWP_SHOWWINDOW, SWP_NOSIZE = 0x0010, 0x0040, 0x0001
BLUE, WHITE = 0x00F07A1E, 0x00FFFFFF          # BGR: #1E7AF0
STATE = os.path.join(tempfile.gettempdir(), "winctl-ghost.json")

# The classic arrow, tip at (0, 0), in 96-dpi pixels.
ARROW = [(0, 0), (0, 25), (6, 19), (11, 30), (15, 28), (10, 18), (18, 18)]


class WNDCLASSW(ctypes.Structure):
    _fields_ = [("style", wintypes.UINT), ("lpfnWndProc", WNDPROC), ("cbClsExtra", ctypes.c_int),
                ("cbWndExtra", ctypes.c_int), ("hInstance", wintypes.HINSTANCE), ("hIcon", wintypes.HICON),
                ("hCursor", wintypes.HANDLE), ("hbrBackground", wintypes.HBRUSH),
                ("lpszMenuName", wintypes.LPCWSTR), ("lpszClassName", wintypes.LPCWSTR)]


@WNDPROC
def _wndproc(hwnd, msg, wparam, lparam):
    return user32.DefWindowProcW(hwnd, msg, wparam, lparam)


_registered: set[str] = set()


def _class(name: str, color: int) -> str:
    if name not in _registered:
        wc = WNDCLASSW()
        wc.lpfnWndProc = _wndproc
        wc.hInstance = kernel32.GetModuleHandleW(None)
        wc.hbrBackground = gdi32.CreateSolidBrush(color)
        wc.lpszClassName = name
        user32.RegisterClassW(ctypes.byref(wc))
        _registered.add(name)
    return name


def scale() -> float:
    try:
        return max(1.0, user32.GetDpiForSystem() / 96)
    except (AttributeError, OSError):  # pragma: no cover
        return 1.0


def arrow_points(s: float, grow: float = 0.0) -> list[tuple[int, int]]:
    """The arrow scaled by s; grow pushes every point out from its middle (an outline)."""
    cx = sum(x for x, _ in ARROW) / len(ARROW)
    cy = sum(y for _, y in ARROW) / len(ARROW)
    out = []
    for x, y in ARROW:
        dx, dy = x - cx, y - cy
        d = max(1e-6, (dx * dx + dy * dy) ** 0.5)
        out.append((round((x + dx / d * grow) * s + 2 * s), round((y + dy / d * grow) * s + 2 * s)))
    return out


def _window(cls: str, color: int, w: int, h: int, region, alpha: int = 255):
    hwnd = user32.CreateWindowExW(EX_STYLE, _class(cls, color), "", WS_POPUP, -100, -100, w, h,
                                  None, None, kernel32.GetModuleHandleW(None), None)
    user32.SetLayeredWindowAttributes(hwnd, 0, alpha, 0x2)         # LWA_ALPHA
    user32.SetWindowRgn(hwnd, region, True)
    return hwnd


def _polygon(points):
    arr = (wintypes.POINT * len(points))(*[wintypes.POINT(x, y) for x, y in points])
    return gdi32.CreatePolygonRgn(arr, len(points), 2)              # WINDING


def pump() -> None:
    msg = wintypes.MSG()
    while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 1):    # PM_REMOVE
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))


def last_position() -> tuple[int, int] | None:
    try:
        with open(STATE, encoding="utf-8") as f:
            data = json.load(f)
        if time.time() - float(data.get("t", 0)) < 600:
            return int(data["x"]), int(data["y"])
    except (OSError, ValueError, KeyError, TypeError):
        pass
    return None


class Pointer:
    """The blue arrow (with a white outline) and the click ring."""

    def __init__(self):
        s = scale()
        self.s = s
        size_w, size_h = round(24 * s), round(36 * s)
        self.size = (size_w, size_h)
        self.offset = round(2 * s)                                   # the tip inside the window
        self.outline = _window("WinctlGhostOutline", WHITE, size_w, size_h, _polygon(arrow_points(s, 1.6)))
        self.arrow = _window("WinctlGhostArrow", BLUE, size_w, size_h, _polygon(arrow_points(s)))
        self.pos: tuple[int, int] | None = None

    def move(self, x: int, y: int) -> None:
        for hwnd in (self.outline, self.arrow):
            user32.SetWindowPos(hwnd, HWND_TOPMOST, x - self.offset, y - self.offset, 0, 0,
                                SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOSIZE)
        self.pos = (x, y)
        pump()

    def glide(self, path: list[tuple[int, int]], seconds: float) -> None:
        for x, y in path:
            self.move(x, y)
            time.sleep(seconds / max(1, len(path)))

    def ring(self, x: int, y: int, seconds: float = 0.35) -> None:
        """A blue ring that shrinks onto the point: the 'click'."""
        for r in (22, 18, 14, 10):
            r = round(r * self.s)
            outer = gdi32.CreateEllipticRgn(0, 0, 2 * r, 2 * r)
            inner = gdi32.CreateEllipticRgn(round(3 * self.s), round(3 * self.s),
                                            2 * r - round(3 * self.s), 2 * r - round(3 * self.s))
            gdi32.CombineRgn(outer, outer, inner, 4)                 # RGN_DIFF
            gdi32.DeleteObject(inner)
            hwnd = _window("WinctlGhostRing", BLUE, 2 * r, 2 * r, outer, alpha=200)
            user32.SetWindowPos(hwnd, HWND_TOPMOST, x - r, y - r, 0, 0, SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOSIZE)
            pump()
            time.sleep(seconds / 4)
            user32.DestroyWindow(hwnd)
        pump()

    def close(self, linger: float = 0.6) -> None:
        end = time.time() + linger
        while time.time() < end:
            pump()
            time.sleep(0.05)
        for hwnd in (self.arrow, self.outline):
            user32.DestroyWindow(hwnd)
        if self.pos:
            try:
                with open(STATE, "w", encoding="utf-8") as f:
                    json.dump({"x": self.pos[0], "y": self.pos[1], "t": time.time()}, f)
            except OSError:
                pass
