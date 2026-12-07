"""Windows desktop control in one call: find a window, bring it forward, lay
windows out, and move the real mouse to click, scroll and press keys.

Standard library only (ctypes). Every command prints one JSON object.

    python winctl.py windows [--app msedge.exe] [--title TEXT]
    python winctl.py front WINDOW
    python winctl.py layout [--agent TITLE] [--frac 0.375]
    python winctl.py place WINDOW [--side right|left|full] [--agent TITLE]
    python winctl.py click WINDOW (--at X,Y | --bounds X,Y,W,H) [--double] [--right] [--wait-change SEC]
    python winctl.py scroll WINDOW (--down N | --up N) [--at X,Y]
    python winctl.py key WINDOW KEYS          e.g. alt+left, ctrl+f, pagedown, enter

WINDOW is a window handle (the window_id of a computer_use capture) or part of
a title. Coordinates are screen pixels, the same space as the `bounds` of a
computer_use capture.

Why this exists: an agent's own window usually holds the foreground, and
Windows refuses to hand it to another process. A click then fails with
"foreground_unavailable" or lands in the wrong window, and each retry costs a
round trip. Here one call brings the window forward the way Windows allows
(an Alt tap and an attached input queue), checks that it worked, moves the
mouse there in a visible glide, acts, and reports what changed.
"""
from __future__ import annotations

import argparse
import ctypes
import json
import sys
import time
from ctypes import wintypes

if sys.platform != "win32":  # pragma: no cover - the CLI is Windows-only
    raise SystemExit(json.dumps({"ok": False, "error": "winctl.py runs on Windows only"}))

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

# Screen pixels as a computer_use capture reports them, whatever the scaling.
try:
    user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))  # per-monitor v2
except (AttributeError, OSError):  # pragma: no cover - older Windows
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except (AttributeError, OSError):
        pass

user32.GetForegroundWindow.restype = wintypes.HWND
user32.GetAncestor.restype = wintypes.HWND
user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
user32.MonitorFromWindow.restype = wintypes.HANDLE
user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]

SW_RESTORE, SW_SHOW = 9, 5
GA_ROOT, GA_ROOTOWNER = 2, 3
SWP_NOZORDER, SWP_NOACTIVATE = 0x0004, 0x0010
MOUSE_LEFTDOWN, MOUSE_LEFTUP = 0x0002, 0x0004
MOUSE_RIGHTDOWN, MOUSE_RIGHTUP = 0x0008, 0x0010
MOUSE_WHEEL = 0x0800
KEYUP = 0x0002
VK_MENU = 0x12

# The agent's own window, kept on the left in `layout`. First match wins.
AGENT_TITLES = ("Hermes",)

VK = {
    "alt": 0x12, "ctrl": 0x11, "control": 0x11, "shift": 0x10,
    "enter": 0x0D, "return": 0x0D, "esc": 0x1B, "escape": 0x1B, "tab": 0x09, "space": 0x20,
    "backspace": 0x08, "delete": 0x2E, "del": 0x2E, "insert": 0x2D,
    "left": 0x25, "up": 0x26, "right": 0x27, "down": 0x28,
    "pageup": 0x21, "pgup": 0x21, "pagedown": 0x22, "pgdn": 0x22, "home": 0x24, "end": 0x23,
    **{f"f{i}": 0x6F + i for i in range(1, 13)},
}
EXTENDED = {0x25, 0x26, 0x27, 0x28, 0x21, 0x22, 0x24, 0x23, 0x2D, 0x2E}


class MONITORINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]


# ── Pure helpers (tested without a desktop) ─────────────────────────────────

def parse_point(text: str) -> tuple[int, int]:
    parts = [p for p in text.replace(";", ",").replace(" ", ",").split(",") if p]
    if len(parts) != 2:
        raise ValueError(f"expected X,Y, got {text!r}")
    return round(float(parts[0])), round(float(parts[1]))


def bounds_center(text: str) -> tuple[int, int]:
    """Centre of `X,Y,W,H` (a capture's bounds; brackets allowed)."""
    parts = [p for p in text.strip("[]() ").replace(";", ",").replace(" ", ",").split(",") if p]
    if len(parts) != 4:
        raise ValueError(f"expected X,Y,W,H, got {text!r}")
    x, y, w, h = (float(p) for p in parts)
    return round(x + w / 2), round(y + h / 2)


def split_area(work: tuple[int, int, int, int], frac: float) -> tuple[tuple, tuple]:
    """(left, right) rectangles as (x, y, w, h) of a work area (l, t, r, b)."""
    left, top, right, bottom = work
    cut = left + round((right - left) * frac)
    return (left, top, cut - left, bottom - top), (cut, top, right - cut, bottom - top)


def glide_path(start: tuple[int, int], end: tuple[int, int], steps: int) -> list[tuple[int, int]]:
    """Eased points from start to end (ends exactly on end)."""
    steps = max(1, steps)
    out = []
    for i in range(1, steps + 1):
        t = i / steps
        t = t * t * (3 - 2 * t)  # smoothstep: starts and stops gently
        out.append((round(start[0] + (end[0] - start[0]) * t), round(start[1] + (end[1] - start[1]) * t)))
    return out


def parse_keys(text: str) -> list[int]:
    keys = []
    for part in text.lower().replace(" ", "").split("+"):
        if part in VK:
            keys.append(VK[part])
        elif len(part) == 1 and part.isalnum():
            keys.append(ord(part.upper()))
        else:
            raise ValueError(f"unknown key {part!r}; known: {', '.join(sorted(VK))}, letters, digits")
    return keys


def inside(point: tuple[int, int], rect: tuple[int, int, int, int]) -> bool:
    return rect[0] <= point[0] < rect[2] and rect[1] <= point[1] < rect[3]


# ── Windows ──────────────────────────────────────────────────────────────────

def _text(hwnd) -> str:
    n = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value


def _rect(hwnd) -> tuple[int, int, int, int]:
    r = wintypes.RECT()
    user32.GetWindowRect(hwnd, ctypes.byref(r))
    return r.left, r.top, r.right, r.bottom


def _pid(hwnd) -> int:
    pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    return pid.value


def _exe(pid: int) -> str:
    h = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(520)
        size = wintypes.DWORD(520)
        if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
            return buf.value.rsplit("\\", 1)[-1]
        return ""
    finally:
        kernel32.CloseHandle(h)


def top_windows() -> list[dict]:
    """Visible, titled top-level windows in z-order (front first)."""
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def visit(hwnd, _):
        if user32.IsWindowVisible(hwnd) and user32.GetWindowTextLengthW(hwnd):
            l, t, r, b = _rect(hwnd)
            if r - l > 120 and b - t > 80:
                found.append(int(hwnd))
        return True

    user32.EnumWindows(visit, 0)
    fg = user32.GetForegroundWindow()
    out = []
    for hwnd in found:
        pid = _pid(hwnd)
        out.append({"window_id": hwnd, "pid": pid, "app": _exe(pid), "title": _text(hwnd),
                    "rect": list(_rect(hwnd)), "minimized": bool(user32.IsIconic(hwnd)),
                    "foreground": hwnd == fg})
    return out


def resolve(spec: str, app: str | None = None) -> int:
    """A window handle from a number or a piece of its title (front-most match)."""
    spec = str(spec).strip()
    if spec.isdigit() or spec.lower().startswith("0x"):
        hwnd = int(spec, 0)
        if not user32.IsWindow(hwnd):
            raise LookupError(f"no window {spec}: it was closed, capture or list again")
        return hwnd
    wins = top_windows()
    if app:
        wins = [w for w in wins if w["app"].lower() == app.lower()]
    exact = [w for w in wins if w["title"] == spec]
    part = [w for w in wins if spec.lower() in w["title"].lower()]
    pick = (exact or part)
    if not pick:
        raise LookupError(f"no visible window with {spec!r} in its title")
    return pick[0]["window_id"]


def agent_window(title: str | None = None) -> int | None:
    for want in ((title,) if title else AGENT_TITLES):
        for w in top_windows():
            if w["title"] == want:
                return w["window_id"]
    return None


def is_front(hwnd: int) -> bool:
    fg = user32.GetForegroundWindow()
    if not fg:
        return False
    return int(fg) == hwnd or int(user32.GetAncestor(fg, GA_ROOTOWNER) or 0) == hwnd \
        or int(user32.GetAncestor(fg, GA_ROOT) or 0) == hwnd


def front(hwnd: int) -> bool:
    """Bring a window forward. Windows lets a process take the foreground right
    after an Alt press, or with its input queue attached to the current one."""
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
    for _ in range(3):
        if is_front(hwnd):
            return True
        fg = user32.GetForegroundWindow()
        fg_thread = user32.GetWindowThreadProcessId(fg, None) if fg else 0
        me = kernel32.GetCurrentThreadId()
        attached = bool(fg_thread and fg_thread != me and user32.AttachThreadInput(me, fg_thread, True))
        try:
            user32.keybd_event(VK_MENU, 0, 0, 0)
            user32.keybd_event(VK_MENU, 0, KEYUP, 0)
            user32.ShowWindow(hwnd, SW_SHOW)
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            user32.SwitchToThisWindow(hwnd, True)
        finally:
            if attached:
                user32.AttachThreadInput(me, fg_thread, False)
        time.sleep(0.15)
    return is_front(hwnd)


def work_area(hwnd: int) -> tuple[int, int, int, int]:
    mon = user32.MonitorFromWindow(hwnd, 2)  # MONITOR_DEFAULTTONEAREST
    info = MONITORINFO()
    info.cbSize = ctypes.sizeof(MONITORINFO)
    user32.GetMonitorInfoW(mon, ctypes.byref(info))
    r = info.rcWork
    return r.left, r.top, r.right, r.bottom


def _frame_margins(hwnd: int) -> tuple[int, int, int, int]:
    """The invisible resize borders Windows 10/11 adds around a window."""
    frame = wintypes.RECT()
    try:
        if ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(frame), ctypes.sizeof(frame)):
            return 0, 0, 0, 0
    except OSError:  # pragma: no cover
        return 0, 0, 0, 0
    l, t, r, b = _rect(hwnd)
    return frame.left - l, frame.top - t, r - frame.right, b - frame.bottom


def move(hwnd: int, x: int, y: int, w: int, h: int) -> None:
    if user32.IsZoomed(hwnd) or user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
        time.sleep(0.1)
    ml, mt, mr, mb = _frame_margins(hwnd)
    user32.SetWindowPos(hwnd, None, x - ml, y - mt, w + ml + mr, h + mt + mb, SWP_NOZORDER | SWP_NOACTIVATE)


def layout_rects(agent: int | None, frac: float, ref: int) -> tuple[tuple, tuple]:
    """(agent area, work area right of it). The agent's current right edge wins
    when it already sits on the left; otherwise `frac` of the screen."""
    work = work_area(agent or ref)
    left_area, right_area = split_area(work, frac)
    if agent and not user32.IsZoomed(agent) and not user32.IsIconic(agent):
        l, t, r, b = _rect(agent)
        ml, _mt, mr, _mb = _frame_margins(agent)
        if l + ml <= work[0] + 8 and work[0] + 200 < r - mr < work[2] - 300:
            cut = r - mr
            left_area = (work[0], work[1], cut - work[0], work[3] - work[1])
            right_area = (cut, work[1], work[2] - cut, work[3] - work[1])
    return left_area, right_area


# ── Input ────────────────────────────────────────────────────────────────────

def cursor() -> tuple[int, int]:
    p = wintypes.POINT()
    user32.GetCursorPos(ctypes.byref(p))
    return p.x, p.y


def glide(to: tuple[int, int], seconds: float = 0.45) -> None:
    """Move the visible mouse pointer there, eased, so viewers can follow it."""
    steps = max(8, int(seconds * 60))
    for x, y in glide_path(cursor(), to, steps):
        user32.SetCursorPos(x, y)
        time.sleep(seconds / steps)
    user32.SetCursorPos(*to)


def press(keys: list[int]) -> None:
    for vk in keys:
        user32.keybd_event(vk, 0, 0x0001 if vk in EXTENDED else 0, 0)
    for vk in reversed(keys):
        user32.keybd_event(vk, 0, KEYUP | (0x0001 if vk in EXTENDED else 0), 0)


def _ready(spec: str, app: str | None) -> tuple[int, dict]:
    hwnd = resolve(spec, app)
    ok = front(hwnd)
    info = {"window_id": hwnd, "title": _text(hwnd), "front": ok}
    if not ok:
        fg = user32.GetForegroundWindow()
        info["foreground_now"] = _text(fg) if fg else ""
    return hwnd, info


def _wait_change(hwnd: int, before_title: str, before_fg: int, seconds: float) -> dict:
    deadline = time.time() + seconds
    while time.time() < deadline:
        time.sleep(0.2)
        if not user32.IsWindow(hwnd):
            return {"changed": True, "how": "window closed"}
        title = _text(hwnd)
        if title != before_title:
            return {"changed": True, "how": "title", "title_after": title}
        fg = int(user32.GetForegroundWindow() or 0)
        if fg and fg != before_fg and _pid(fg) == _pid(hwnd):
            return {"changed": True, "how": "new window", "window_after": fg, "title_after": _text(fg)}
    return {"changed": False, "hint": "nothing visible changed: capture again before another click"}


# ── Commands ─────────────────────────────────────────────────────────────────

def cmd_windows(a) -> dict:
    wins = top_windows()
    if a.app:
        wins = [w for w in wins if w["app"].lower() == a.app.lower()]
    if a.title:
        wins = [w for w in wins if a.title.lower() in w["title"].lower()]
    return {"ok": True, "windows": wins}


def cmd_front(a) -> dict:
    _hwnd, info = _ready(a.window, a.app)
    return {"ok": info["front"], **info}


def cmd_layout(a) -> dict:
    agent = agent_window(a.agent)
    if not agent:
        return {"ok": False, "error": f"no agent window titled {a.agent or AGENT_TITLES[0]!r}"}
    left_area, right_area = layout_rects(agent, a.frac, agent)
    move(agent, *left_area)
    return {"ok": True, "agent": agent, "agent_area": left_area, "right_area": right_area}


def cmd_place(a) -> dict:
    hwnd = resolve(a.window, a.app)
    agent = agent_window(a.agent)
    if a.side == "full":
        l, t, r, b = work_area(hwnd)
        area = (l, t, r - l, b - t)
    else:
        left_area, right_area = layout_rects(agent if agent != hwnd else None, a.frac, hwnd)
        area = right_area if a.side == "right" else left_area
    move(hwnd, *area)
    ok = front(hwnd) if not a.no_front else True
    return {"ok": True, "window_id": hwnd, "title": _text(hwnd), "area": area, "front": ok}


def cmd_click(a) -> dict:
    point = bounds_center(a.bounds) if a.bounds else parse_point(a.at)
    hwnd, info = _ready(a.window, a.app)
    rect = _rect(hwnd)
    if not inside(point, rect):
        return {"ok": False, **info, "error": f"{list(point)} is outside the window {list(rect)}: the window "
                "moved or the capture is old; capture again and use the new bounds"}
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; nothing was clicked"}
    before_fg = int(user32.GetForegroundWindow() or 0)
    glide(point, a.glide)
    time.sleep(0.12)
    down, up = (MOUSE_RIGHTDOWN, MOUSE_RIGHTUP) if a.right else (MOUSE_LEFTDOWN, MOUSE_LEFTUP)
    for _ in range(2 if a.double else 1):
        user32.mouse_event(down, 0, 0, 0, 0)
        time.sleep(0.05)
        user32.mouse_event(up, 0, 0, 0, 0)
        time.sleep(0.08)
    out = {"ok": True, **info, "clicked": list(point)}
    if a.wait_change:
        out.update(_wait_change(hwnd, info["title"], before_fg, a.wait_change))
    return out


def cmd_scroll(a) -> dict:
    hwnd, info = _ready(a.window, a.app)
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; nothing was scrolled"}
    l, t, r, b = _rect(hwnd)
    point = parse_point(a.at) if a.at else ((l + r) // 2, t + (b - t) * 3 // 5)
    if not inside(point, (l, t, r, b)):
        return {"ok": False, **info, "error": f"{list(point)} is outside the window {[l, t, r, b]}"}
    glide(point, a.glide)
    ticks = a.down or a.up
    delta = -120 if a.down else 120
    for _ in range(ticks):
        user32.mouse_event(MOUSE_WHEEL, 0, 0, delta, 0)
        time.sleep(0.09)
    return {"ok": True, **info, "scrolled": ("down" if a.down else "up"), "ticks": ticks, "at": list(point)}


def cmd_key(a) -> dict:
    keys = parse_keys(a.keys)
    hwnd, info = _ready(a.window, a.app)
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; no key was sent"}
    before_fg = int(user32.GetForegroundWindow() or 0)
    press(keys)
    out = {"ok": True, **info, "keys": a.keys}
    if a.wait_change:
        out.update(_wait_change(hwnd, info["title"], before_fg, a.wait_change))
    return out


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="winctl.py", description=__doc__.split("\n\n")[0])
    sub = p.add_subparsers(dest="cmd", required=True)

    def win(sp):
        sp.add_argument("window", help="window_id (handle) or part of the title")
        sp.add_argument("--app", help="limit title matching to this program, e.g. msedge.exe")

    s = sub.add_parser("windows", help="visible windows, front first")
    s.add_argument("--app")
    s.add_argument("--title")
    s.set_defaults(fn=cmd_windows)

    s = sub.add_parser("front", help="bring a window forward")
    win(s)
    s.set_defaults(fn=cmd_front)

    s = sub.add_parser("layout", help="the agent's window on the left")
    s.add_argument("--agent", help=f"its title (default {AGENT_TITLES[0]!r})")
    s.add_argument("--frac", type=float, default=0.375, help="share of the screen it gets (default 0.375)")
    s.set_defaults(fn=cmd_layout)

    s = sub.add_parser("place", help="a window beside the agent's (right by default)")
    win(s)
    s.add_argument("--side", choices=("right", "left", "full"), default="right")
    s.add_argument("--agent")
    s.add_argument("--frac", type=float, default=0.375)
    s.add_argument("--no-front", action="store_true")
    s.set_defaults(fn=cmd_place)

    s = sub.add_parser("click", help="glide the mouse there and click")
    win(s)
    g = s.add_mutually_exclusive_group(required=True)
    g.add_argument("--at", help="X,Y screen pixels")
    g.add_argument("--bounds", help="X,Y,W,H from a capture; clicks the centre")
    s.add_argument("--double", action="store_true")
    s.add_argument("--right", action="store_true")
    s.add_argument("--wait-change", type=float, default=0, help="seconds to wait for a new title or window")
    s.add_argument("--glide", type=float, default=0.45, help="seconds the pointer takes to get there")
    s.set_defaults(fn=cmd_click)

    s = sub.add_parser("scroll", help="glide over the window and turn the wheel")
    win(s)
    g = s.add_mutually_exclusive_group(required=True)
    g.add_argument("--down", type=int)
    g.add_argument("--up", type=int)
    s.add_argument("--at", help="X,Y (default: the middle of the window)")
    s.add_argument("--glide", type=float, default=0.35)
    s.set_defaults(fn=cmd_scroll)

    s = sub.add_parser("key", help="a key or combination to the window, e.g. alt+left")
    win(s)
    s.add_argument("keys")
    s.add_argument("--wait-change", type=float, default=0)
    s.set_defaults(fn=cmd_key)
    return p


def main(argv=None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    args = build_parser().parse_args(argv)
    try:
        out = args.fn(args)
    except (LookupError, ValueError) as exc:
        out = {"ok": False, "error": str(exc)}
    print(json.dumps(out, ensure_ascii=False))
    return 0 if out.get("ok") else 3


if __name__ == "__main__":
    raise SystemExit(main())
