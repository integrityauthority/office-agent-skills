# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Windows desktop control in one call: find a window, bring it forward, lay
windows out, and move the real mouse to click, scroll and press keys.

Standard library only (ctypes). Every command prints one JSON object.

    python winctl.py windows [--app msedge.exe] [--title TEXT]
    python winctl.py front WINDOW
    python winctl.py layout [--agent TITLE] [--frac 0.375]
    python winctl.py place WINDOW [--side right|left|full] [--agent TITLE]
    python winctl.py find WINDOW [--name TEXT] [--role link] [--limit 15]
    python winctl.py read WINDOW [--limit 80]
    python winctl.py click WINDOW (--name TEXT [--role R] [--nth N] | --at X,Y | --bounds X,Y,W,H)
                                  [--double] [--right] [--wait-change SEC]
    python winctl.py type WINDOW TEXT [--name FIELD] [--replace] [--enter]
    python winctl.py scroll WINDOW (--down N | --up N) [--at X,Y]
    python winctl.py key WINDOW KEYS          e.g. alt+left, ctrl+f, pagedown, enter
    python winctl.py back WINDOW              the browser's Back button

WINDOW is a window handle (the window_id of a computer_use capture) or part of
a title. Coordinates are screen pixels, the same space as the `bounds` of a
computer_use capture.

Why this exists: an agent's own window usually holds the foreground, and
Windows refuses to hand it to another process. A click then fails with
"foreground_unavailable" or lands in the wrong window, and each retry costs a
round trip. Here one call brings the window forward the way Windows allows
(an Alt tap and an attached input queue), checks that it worked, moves the
mouse there in a visible glide, acts, and reports what changed. `find`,
`read` and `click --name` take the controls from UI Automation (uia.py): the
target is found by its name, on screen or scrolled into view, so a click
needs no screenshot and survives the user scrolling or moving the window.

The mouse is the user's. `click --name`, `type --name`, `scroll` and `back`
work in the background through UI Automation: the control is pressed, the
field filled, the page scrolled without the mouse and without bringing the
window forward, while a blue pointer of winctl's own (ghost.py) shows where.
The user keeps their mouse and can work on. Only where a control offers no
such action (or with --real, --at, --bounds, key) does winctl use the real
mouse and keyboard: then it waits until they have been idle for a moment and
stops a glide the user interrupts. Both give `"user_active": true`, and
nothing is clicked.
"""
from __future__ import annotations

import argparse
import ctypes
import json
import os
import re
import sys
import time
from ctypes import wintypes

if sys.platform != "win32":  # pragma: no cover - the CLI is Windows-only
    raise SystemExit(json.dumps({"ok": False, "error": "winctl.py runs on Windows only"}))

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uia  # noqa: E402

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


# ── The Send guard ───────────────────────────────────────────────────────────
# winctl never sends mail. In a window of a desktop mail client it refuses to
# press a control named Send (by name, by automation id, or under a clicked
# point) and the usual send shortcuts. This is a guard rail against an
# accident -- a click on the wrong button, a misread name -- not a security
# boundary: anything able to run winctl can also move the mouse itself. Web
# mail in a browser is not covered.
MAIL_APPS = frozenset({"outlook.exe", "olk.exe", "thunderbird.exe", "hxoutlook.exe", "hxmail.exe"})
# Send in the languages Outlook and Thunderbird ship in most often; compared
# case- and accent-insensitively (uia.fold).
SEND_NAMES = frozenset(uia.fold(n) for n in (
    "Send", "Send now", "Send message", "Send email", "Send mail",
    "Küldés", "Küldés most", "Senden", "Jetzt senden", "Envoyer", "Envoyer maintenant", "Enviar",
    "Enviar agora", "Enviar ahora", "Invia", "Invia ora", "Verzenden", "Nu verzenden", "Wyślij",
    "Odeslat", "Odoslať", "Trimite", "Pošalji", "Pošlji", "Skicka", "Send nu", "Lähetä", "Saada",
    "Sūtīt", "Siųsti", "Изпрати", "Отправить", "Надіслати", "Αποστολή", "Gönder", "送信", "发送", "傳送", "보내기",
))
_SEND_ID = re.compile(r"(?<![a-z])send(?![a-z])|sendbutton|send_?(now|message|mail|email)", re.I)
# Outlook: Alt+S and Ctrl+Enter send; Thunderbird: Ctrl+Enter.
SEND_SHORTCUTS = ({VK["alt"], ord("S")}, {VK["ctrl"], VK["enter"]})
SEND_REFUSAL = ("refused: this is the Send button of a mail client; desktop-live never sends mail. "
                "Ask the user to check the message and press Send themselves.")
GUARD_NOTE = "a guard rail against accidental sending, not a security boundary"


def is_mail_app(exe: str) -> bool:
    return (exe or "").lower() in MAIL_APPS


def is_send_control(name: str, automation_id: str = "") -> bool:
    """True for a control named Send (any listed language), also with a
    shortcut after it ("Send (Ctrl+Enter)", "&Send"), or whose automation id
    says send."""
    text = uia.fold((name or "").replace("&", ""))
    text = re.sub(r"\s*[\(\[].*?[\)\]]\s*$", "", text)               # "send (ctrl+enter)"
    text = re.sub(r"\s+(ctrl|alt|strg)\s*\+\s*\w+$", "", text).strip(" .…:")
    return text in SEND_NAMES or bool(_SEND_ID.search(automation_id or ""))


def is_send_shortcut(keys: list[int]) -> bool:
    return set(keys) in SEND_SHORTCUTS


_ICON_GLYPHS = re.compile("[\ue000-\uf8ff\u200b\u200e\u200f]")


def clean(text: str, limit: int = 100) -> str:
    """A control's name as a person reads it: icon-font glyphs out, one line, capped."""
    text = " ".join(_ICON_GLYPHS.sub("", text or "").split())
    return text if len(text) <= limit else text[:limit - 1] + "…"


def in_area(bounds, area) -> bool:
    """Is the centre of bounds (x, y, w, h) inside area (x, y, w, h)?"""
    x, y, w, h = area
    return inside((bounds[0] + bounds[2] // 2, bounds[1] + bounds[3] // 2), (x, y, x + w, y + h))


def is_chrome(hit: dict, page) -> bool:
    """A browser's own control (tab, toolbar button), not part of the page: on
    screen but outside the page. Off-screen page content lies above or below it."""
    x, y, w, h = page
    cx, cy = hit["bounds"][0] + hit["bounds"][2] // 2, hit["bounds"][1] + hit["bounds"][3] // 2
    return not x <= cx < x + w or (hit["on_screen"] and not y <= cy < y + h)


def rank(hits: list[dict], wanted: str = "", prefer: tuple = (), page=None) -> list[dict]:
    """Inside the web page before the browser's own tabs and buttons (a link
    further down the page beats a tab of the same name); then on screen, an
    exact name before a partial one, a preferred (clickable) role before the
    rest, and reading order: top to bottom, left to right."""
    want = uia.fold(wanted) if wanted else ""

    def key(h):
        exact = 0 if want and uia.fold(h["name"]) == want else 1
        role = 0 if not prefer or h["role"] in prefer else 1
        return (1 if page and is_chrome(h, page) else 0, 0 if h["on_screen"] else 1,
                exact, role, h["bounds"][1] // 8, h["bounds"][0])
    return sorted(hits, key=key)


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


class UserActive(Exception):
    """The user is using the mouse or keyboard: winctl steps back."""


class LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("dwTime", wintypes.DWORD)]


def idle_ms() -> int:
    info = LASTINPUTINFO()
    info.cbSize = ctypes.sizeof(info)
    user32.GetLastInputInfo(ctypes.byref(info))
    return (kernel32.GetTickCount() - info.dwTime) & 0xFFFFFFFF


def wait_idle(quiet_ms: int = 700, max_s: float = 4.0) -> None:
    """Wait until the user has left mouse and keyboard alone for quiet_ms."""
    deadline = time.time() + max_s
    while idle_ms() < quiet_ms:
        if time.time() > deadline:
            raise UserActive("the user is using the mouse or keyboard")
        time.sleep(0.1)


def glide(to: tuple[int, int], seconds: float = 0.45, watch: bool = True) -> None:
    """Move the visible mouse pointer there, eased, so viewers can follow it.
    Stops when the user moves the mouse meanwhile."""
    steps = max(8, int(seconds * 60))
    for x, y in glide_path(cursor(), to, steps):
        user32.SetCursorPos(x, y)
        time.sleep(seconds / steps)
        now = cursor()
        if watch and abs(now[0] - x) + abs(now[1] - y) > 6:
            raise UserActive("the user moved the mouse")
    user32.SetCursorPos(*to)


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_size_t)]


class _INPUTUNION(ctypes.Union):
    _fields_ = [("ki", KEYBDINPUT), ("pad", ctypes.c_byte * 32)]


class INPUT(ctypes.Structure):
    _fields_ = [("type", wintypes.DWORD), ("u", _INPUTUNION)]


def utf16_units(text: str) -> list[int]:
    """The UTF-16 code units a Unicode keystroke sends (a surrogate pair is two)."""
    data = text.replace("\r\n", "\n").encode("utf-16-le")
    return [int.from_bytes(data[i:i + 2], "little") for i in range(0, len(data), 2)]


def type_text(text: str, delay: float = 0.012) -> None:
    """Types text as Unicode keystrokes: accents arrive as they are, whatever the
    keyboard layout. A line break is Enter."""
    for unit in utf16_units(text):
        if unit == 0x0A:
            press([0x0D])
            continue
        events = (INPUT * 2)()
        for j, flags in enumerate((0x0004, 0x0004 | KEYUP)):   # KEYEVENTF_UNICODE
            events[j].type = 1                                   # INPUT_KEYBOARD
            events[j].u.ki = KEYBDINPUT(0, unit, flags, 0, 0)
        user32.SendInput(2, events, ctypes.sizeof(INPUT))
        time.sleep(delay)


def press(keys: list[int]) -> None:
    for vk in keys:
        user32.keybd_event(vk, 0, 0x0001 if vk in EXTENDED else 0, 0)
    for vk in reversed(keys):
        user32.keybd_event(vk, 0, KEYUP | (0x0001 if vk in EXTENDED else 0), 0)


def _ready(spec: str, app: str | None, yield_to_user: bool = False) -> tuple[int, dict]:
    hwnd = resolve(spec, app)
    if yield_to_user:
        wait_idle()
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
    return {"changed": False, "hint": "nothing visible changed: find or capture again before another click"}


# ── Controls (UI Automation) ─────────────────────────────────────────────────

_AUTOMATION = None


def automation() -> "uia.Automation":
    global _AUTOMATION
    if _AUTOMATION is None:
        _AUTOMATION = uia.Automation()
    return _AUTOMATION


def _hit(el, win_rect) -> dict | None:
    l, t, r, b = el.rect
    if r - l < 2 or b - t < 2:
        return None
    on = (not el.offscreen) and inside(((l + r) // 2, (t + b) // 2), win_rect)
    return {"role": el.role, "name": clean(el.name, 160), "bounds": [l, t, r - l, b - t], "on_screen": on,
            "_el": el}


def public(hit: dict) -> dict:
    """A control as printed: without the live UI Automation element."""
    return {k: v for k, v in hit.items() if k != "_el"}


def controls(hwnd: int, name: str | None = None, role: str | None = None) -> list[dict]:
    """The window's named controls; with name, those whose name contains it
    (case and accents ignored); with role, of that role."""
    auto = automation()
    win = auto.window(hwnd)
    win_rect = _rect(hwnd)
    role_name = None
    if role:
        role_id = uia.ROLE_IDS.get(role.lower())
        if role_id is None:
            raise ValueError(f"unknown role {role!r}; known: {', '.join(sorted(set(uia.ROLES.values())))}")
        role_name = uia.ROLES[role_id]
    want = uia.fold(name) if name else ""
    cond = auto.name_contains(name) if name else (auto.role_is(uia.ROLE_IDS[role_name]) if role_name else auto.true())
    try:
        elements = win.find_all(cond)
    finally:
        auto.release(cond)
    if name and not elements:
        # UI Automation ignores case but not accents: "Resume" for "Résumé".
        cond = auto.true()
        try:
            elements = win.find_all(cond)
        finally:
            auto.release(cond)
    out = []
    for el in elements:
        try:
            if role_name and el.role != role_name:
                continue
            if want and want not in uia.fold(el.name):
                continue
            hit = _hit(el, win_rect)
        except OSError:
            continue
        if hit and hit["name"]:
            out.append(hit)
    return out


def _numbered(hits: list[dict]) -> list[dict]:
    return [{"n": i, **public(h)} for i, h in enumerate(hits, 1)]


def page_of(hwnd: int) -> list[int] | None:
    """The web page's bounds in a browser window (None elsewhere)."""
    try:
        return page_area(controls(hwnd, role="document"), _rect(hwnd))
    except OSError:
        return None


def _target(a, hwnd: int):
    """For --name: (point, details, element) of the nth match, scrolled into
    view if needed; (None, error details, None) when there is none."""
    hits = rank(controls(hwnd, a.name, a.role), a.name, () if a.role else ACTIONABLE, page_of(hwnd))
    if not a.role:
        hits = ([h for h in hits if h["role"] in ACTIONABLE]
                or [h for h in hits if h["role"] in uia.CLICKABLE]
                or [h for h in hits if h["role"] not in CONTAINERS] or hits)
    if len(hits) < a.nth:
        return None, {"error": f"no control named like {a.name!r}" + (f" ({a.role})" if a.role else "")
                      + (f": {len(hits)} found, asked for number {a.nth}" if hits else ""),
                      "hint": "read lists what is on screen; scroll first when it is further down"}, None
    hit = hits[a.nth - 1]
    el = hit["_el"]
    if not hit["on_screen"]:
        try:
            if el.scroll_into_view():
                time.sleep(0.5)
                hit = _hit(el, _rect(hwnd)) or hit
        except OSError:
            pass
    if not hit["on_screen"]:
        return None, {"error": f"{hit['name']!r} is off screen and would not scroll into view",
                      "hint": "scroll the window, then click again", "target": public(hit)}, None
    x, y, w, h = hit["bounds"]
    return (x + w // 2, y + h // 2), {"target": {"role": hit["role"], "name": hit["name"]}}, el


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


CONTAINERS = {"pane", "document", "window", "group", "custom", "titlebar", "other"}
# A link or button inside a list entry is what to click, not the entry's middle;
# also what a line of `read` is shown as when the same text has several controls.
ACTIONABLE = frozenset(uia.CLICKABLE) - {"listitem", "dataitem", "treeitem"}


def cmd_find(a) -> dict:
    if not a.name and not a.role:
        return {"ok": False, "error": "give --name, --role or both (read lists everything on screen)"}
    hwnd = resolve(a.window, a.app)
    hits = controls(hwnd, a.name, a.role)
    if not a.role:
        hits = [h for h in hits if h["role"] not in CONTAINERS] or hits
    hits = rank(hits, a.name or "", () if a.role else ACTIONABLE, page_of(hwnd))
    if not a.all:
        on = [h for h in hits if h["on_screen"]]
        hits = on + [h for h in hits if not h["on_screen"]][:max(0, 5 - len(on))]
    out = {"ok": bool(hits), "window_id": hwnd, "title": _text(hwnd), "count": len(hits),
           "controls": _numbered(hits[:a.limit])}
    if not hits:
        out["error"] = f"no control named like {a.name!r}" if a.name else f"no {a.role} control"
        out["hint"] = "read lists what is on screen; scroll, or capture with computer_use for images"
    return out


READ_ROLES = {"text", "link", "button", "menuitem", "tabitem", "listitem", "checkbox", "radio",
              "combobox", "edit", "headeritem", "dataitem", "treeitem", "image", "splitbutton"}


def read_lines(hits: list[dict], limit: int, chars: int) -> tuple[list[str], int]:
    """Screen text in reading order: text as it is, a control as `[role] name`,
    each once. Returns the lines and how many more did not fit."""
    visible = rank([h for h in hits if h["on_screen"] and h["role"] in READ_ROLES])
    names = {uia.fold(h["name"]) for h in visible if h["role"] != "listitem"}
    best: dict[str, dict] = {}
    for h in visible:
        key = uia.fold(h["name"])
        if h["role"] == "listitem" and any(n and n != key and n in key for n in names):
            continue          # a list entry whose title, date and link are lines of their own
        if key not in best:
            best[key] = h
        elif h["role"] in ACTIONABLE and best[key]["role"] not in ACTIONABLE:
            best[key] = {**h, "bounds": best[key]["bounds"]}   # the link, at the text's place
    lines = [h["name"] if h["role"] == "text" else f"[{h['role']}] {h['name']}" for h in best.values()]
    out, total = [], 0
    for line in lines:
        total += len(line) + 1
        if len(out) >= limit or total > chars:
            break
        out.append(line)
    return out, len(lines) - len(out)


def page_area(hits: list[dict], win_rect) -> list[int] | None:
    """The bounds of a web page (or other document) that fills most of the window."""
    l, t, r, b = win_rect
    area = max(1, (r - l) * (b - t))
    docs = [h for h in hits if h["role"] == "document" and h["on_screen"]
            and h["bounds"][2] * h["bounds"][3] >= 0.4 * area]
    return max(docs, key=lambda h: h["bounds"][2] * h["bounds"][3])["bounds"] if docs else None


def cmd_read(a) -> dict:
    """What a person sees in the window, as text: no screenshot, a few hundred tokens.
    In a browser only the page, not the tabs and toolbar (--all for those too)."""
    hwnd = resolve(a.window, a.app)
    hits = controls(hwnd)
    page = None if a.all else page_area(hits, _rect(hwnd))
    if page:
        hits = [c for c in hits if in_area(c["bounds"], page)]
    lines, more = read_lines(hits, a.limit, a.chars)
    out = {"ok": True, "window_id": hwnd, "title": _text(hwnd), "lines": lines, "more": more}
    if page:
        out["only"] = "the page (--all adds the window's own tabs and buttons)"
    return out


# ── In the background: UI Automation and the agent's own pointer ─────────────
# A link or button is "pressed" through its accessibility pattern: no mouse, no
# focus change, the window need not be in front, and the user keeps working.
# A blue pointer of our own (ghost.py) glides there so viewers can follow.

user32.WindowFromPoint.restype = wintypes.HWND
user32.WindowFromPoint.argtypes = [wintypes.POINT]


def visible_at(hwnd: int, point: tuple[int, int]) -> bool:
    """Whether the window is what one sees at that point (not covered)."""
    under = user32.WindowFromPoint(wintypes.POINT(*point))
    return bool(under) and int(user32.GetAncestor(under, GA_ROOT) or 0) == int(hwnd)


def show_pointer(hwnd: int, point: tuple[int, int], seconds: float):
    """The agent's pointer glides to point; None where it would only confuse
    (the spot is covered by another window) or cannot be drawn."""
    if not visible_at(hwnd, point):
        return None
    try:
        import ghost
        pointer = ghost.Pointer()
    except (ImportError, OSError):  # pragma: no cover
        return None
    l, t, r, b = _rect(hwnd)
    start = ghost.last_position() or ((l + r) // 2, (t + b) // 2)
    steps = max(8, int(seconds * 60))
    pointer.glide(glide_path(start, point, steps), seconds)
    return pointer


def _in_thread(fn, timeout: float = 4.0):
    """Run a UI Automation action with a time limit: pressing a button that
    opens a modal dialog can block until the dialog closes."""
    import threading
    box = {}

    def run():
        try:
            uia.ole32.CoInitializeEx(None, 0)
        except OSError:
            pass
        try:
            box["result"] = fn()
        except OSError as exc:
            box["error"] = str(exc)

    t = threading.Thread(target=run, daemon=True)
    t.start()
    t.join(timeout)
    if t.is_alive():
        return "pending"
    return box.get("result")


def background_act(hwnd: int, el, point, seconds: float) -> str | None:
    """Press the control without the mouse. Returns the pattern used,
    "pending" when it is still busy (a dialog opened), None when it offers none."""
    pointer = show_pointer(hwnd, point, seconds)
    before = int(user32.GetForegroundWindow() or 0)
    try:
        how = _in_thread(lambda: el.act(web=is_browser(hwnd)))
        if how and pointer:
            pointer.ring(*point)
        give_focus_back(before, hwnd)
        return how
    finally:
        if pointer:
            pointer.close()


def is_browser(hwnd: int) -> bool:
    """A Chromium window (Edge, Chrome, and apps built on it)."""
    buf = ctypes.create_unicode_buffer(64)
    user32.GetClassNameW(hwnd, buf, 64)
    return buf.value.startswith("Chrome_WidgetWin")


def give_focus_back(before: int, hwnd: int, wait: float = 0.5) -> bool:
    """Some apps come forward when a control is pressed through UI Automation.
    The user was working elsewhere: hand the foreground back to that window."""
    if not before or _pid(before) == _pid(hwnd):
        return False
    deadline = time.time() + wait
    while time.time() < deadline:
        time.sleep(0.1)
        now = int(user32.GetForegroundWindow() or 0)
        if now and now != before and _pid(now) == _pid(hwnd) and user32.IsWindow(before):
            return bool(user32.SetForegroundWindow(before))
    return False


def page_document(hwnd: int):
    """The largest on-screen document of the window (a browser's page), or None."""
    docs = [h for h in controls(hwnd, role="document") if h["on_screen"]]
    if not docs:
        return None
    return max(docs, key=lambda h: h["bounds"][2] * h["bounds"][3])


def _automation_id(el) -> str:
    try:
        return el.automation_id if el is not None else ""
    except OSError:
        return ""


def send_guard(hwnd: int, name: str = "", automation_id: str = "", point=None) -> dict | None:
    """The refusal to give when the control (named, or under point) is the
    Send button of a desktop mail client's window; None otherwise. Best effort:
    a control that cannot be identified is not refused."""
    try:
        app = _exe(_pid(hwnd))
    except OSError:
        return None
    if not is_mail_app(app):
        return None
    if point is not None:
        try:
            el = automation().element_at(*point)
            name, automation_id = (el.name, _automation_id(el)) if el is not None else ("", "")
        except (OSError, LookupError):
            return None
    if not is_send_control(name, automation_id):
        return None
    return {"ok": False, "window_id": hwnd, "title": _text(hwnd), "app": app, "error": SEND_REFUSAL,
            "target": name, "guard": GUARD_NOTE}


def cmd_click(a) -> dict:
    extra, el = {}, None
    if a.name:
        hwnd = resolve(a.window, a.app)
        point, extra, el = _target(a, hwnd)
        if point is None:
            return {"ok": False, "window_id": hwnd, "title": _text(hwnd), **extra}
        refused = send_guard(hwnd, extra["target"]["name"], _automation_id(el))
        if refused:
            return refused
        if not (a.real or a.right or a.double):
            title, before_fg = _text(hwnd), int(user32.GetForegroundWindow() or 0)
            how = background_act(hwnd, el, point, a.glide)
            if how:
                out = {"ok": True, "window_id": hwnd, "title": title, **extra, "clicked": list(point),
                       "via": f"ui automation ({how})", "mouse": "untouched"}
                if how == "pending":
                    out["hint"] = "the control is still busy: a dialog may have opened; read the window"
                elif a.wait_change:
                    out.update(_wait_change(hwnd, title, before_fg, a.wait_change))
                return out
            extra["via"] = "the real mouse (the control takes no background click)"
    else:
        # A click by position: check what is under it before anything moves.
        point = bounds_center(a.bounds) if a.bounds else parse_point(a.at)
        refused = send_guard(resolve(a.window, a.app), point=point)
        if refused:
            return refused
    hwnd, info = _ready(a.window, a.app, yield_to_user=not a.no_yield)
    rect = _rect(hwnd)
    if not inside(point, rect):
        return {"ok": False, **info, "error": f"{list(point)} is outside the window {list(rect)}: the window "
                "moved or the capture is old; capture again and use the new bounds"}
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; nothing was clicked"}
    before_fg = int(user32.GetForegroundWindow() or 0)
    glide(point, a.glide, watch=not a.no_yield)
    time.sleep(0.12)
    down, up = (MOUSE_RIGHTDOWN, MOUSE_RIGHTUP) if a.right else (MOUSE_LEFTDOWN, MOUSE_LEFTUP)
    for _ in range(2 if a.double else 1):
        user32.mouse_event(down, 0, 0, 0, 0)
        time.sleep(0.05)
        user32.mouse_event(up, 0, 0, 0, 0)
        time.sleep(0.08)
    out = {"ok": True, **info, **extra, "clicked": list(point)}
    if a.wait_change:
        out.update(_wait_change(hwnd, info["title"], before_fg, a.wait_change))
    return out


def cmd_type(a) -> dict:
    if a.name and not (a.real or a.enter):
        hwnd = resolve(a.window, a.app)
        role, nth = a.role, getattr(a, "nth", 1)
        a.role, a.nth = a.role or "edit", 1
        point, extra, el = _target(a, hwnd)
        if point is None:
            return {"ok": False, "window_id": hwnd, "title": _text(hwnd), **extra}
        before = _in_thread(el.value)
        if isinstance(before, str):
            text = a.text if a.replace else before + a.text
            pointer = show_pointer(hwnd, point, 0.35)
            fg = int(user32.GetForegroundWindow() or 0)
            try:
                done = _in_thread(lambda: el.set_value(text))
                if done is True and pointer:
                    pointer.ring(*point)
                give_focus_back(fg, hwnd)
            finally:
                if pointer:
                    pointer.close()
            if done is True:
                return {"ok": True, "window_id": hwnd, "title": _text(hwnd), **extra, "typed": len(a.text),
                        "via": "ui automation (value)", "mouse": "untouched"}
        a.role, a.nth = role, nth
    hwnd, info = _ready(a.window, a.app, yield_to_user=not a.no_yield)
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; nothing was typed"}
    extra = {}
    if a.name:
        a.role, a.nth = a.role or "edit", 1
        point, extra, _ = _target(a, hwnd)
        if point is None:
            return {"ok": False, **info, **extra}
        glide(point, 0.35, watch=not a.no_yield)
        user32.mouse_event(MOUSE_LEFTDOWN, 0, 0, 0, 0)
        time.sleep(0.05)
        user32.mouse_event(MOUSE_LEFTUP, 0, 0, 0, 0)
        time.sleep(0.2)
    if a.replace:
        press([0x11, ord("A")])
        press([0x2E])
    type_text(a.text)
    before_fg = int(user32.GetForegroundWindow() or 0)
    if a.enter:
        press([0x0D])
    out = {"ok": True, **info, **extra, "typed": len(a.text)}
    if a.enter and a.wait_change:
        out.update(_wait_change(hwnd, info["title"], before_fg, a.wait_change))
    return out


SCROLL_STEPS_PER_TICK = 6      # ScrollPattern small steps that make one wheel notch
BACK_NAMES = ("back", "vissza", "zuruck", "precedent", "atras", "indietro", "wstecz", "spat")


def cmd_scroll(a) -> dict:
    ticks = a.down or a.up
    if not (a.real or a.at):
        hwnd = resolve(a.window, a.app)
        doc = page_document(hwnd)
        if doc:
            x, y, w, h = doc["bounds"]
            point = (x + w // 2, y + h * 3 // 5)
            pointer = show_pointer(hwnd, point, a.glide)
            try:
                done = _in_thread(lambda: doc["_el"].scroll(ticks * SCROLL_STEPS_PER_TICK, down=bool(a.down)),
                                  timeout=15)
            finally:
                if pointer:
                    pointer.close(linger=0.3)
            if done is True:
                return {"ok": True, "window_id": hwnd, "title": _text(hwnd),
                        "scrolled": ("down" if a.down else "up"), "ticks": ticks,
                        "via": "ui automation (scroll)", "mouse": "untouched"}
    hwnd, info = _ready(a.window, a.app, yield_to_user=not a.no_yield)
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; nothing was scrolled"}
    l, t, r, b = _rect(hwnd)
    point = parse_point(a.at) if a.at else ((l + r) // 2, t + (b - t) * 3 // 5)
    if not inside(point, (l, t, r, b)):
        return {"ok": False, **info, "error": f"{list(point)} is outside the window {[l, t, r, b]}"}
    glide(point, a.glide, watch=not a.no_yield)
    delta = -120 if a.down else 120
    for _ in range(ticks):
        user32.mouse_event(MOUSE_WHEEL, 0, 0, delta, 0)
        time.sleep(0.09)
    return {"ok": True, **info, "scrolled": ("down" if a.down else "up"), "ticks": ticks, "at": list(point)}


def cmd_key(a) -> dict:
    keys = parse_keys(a.keys)
    if is_send_shortcut(keys):
        target = resolve(a.window, a.app)
        try:
            app = _exe(_pid(target))
        except OSError:
            app = ""
        if is_mail_app(app):
            return {"ok": False, "window_id": target, "title": _text(target), "app": app,
                    "error": f"refused: {a.keys} sends the message in a mail client; desktop-live never sends "
                             "mail. Ask the user to press Send themselves.", "guard": GUARD_NOTE}
    hwnd, info = _ready(a.window, a.app, yield_to_user=not a.no_yield)
    if not info["front"]:
        return {"ok": False, **info, "error": "the window would not come forward; no key was sent"}
    before_fg = int(user32.GetForegroundWindow() or 0)
    press(keys)
    out = {"ok": True, **info, "keys": a.keys}
    if a.wait_change:
        out.update(_wait_change(hwnd, info["title"], before_fg, a.wait_change))
    return out


def cmd_back(a) -> dict:
    """The browser's Back button, pressed in the background; Alt+Left if there is none."""
    hwnd = resolve(a.window, a.app)
    title, before_fg = _text(hwnd), int(user32.GetForegroundWindow() or 0)
    page = page_of(hwnd)
    buttons = [h for h in controls(hwnd, role="button")
               if h["on_screen"] and (not page or is_chrome(h, page))
               and uia.fold(h["name"]).startswith(BACK_NAMES)]
    if buttons and not a.real:
        x, y, w, h = buttons[0]["bounds"]
        how = background_act(hwnd, buttons[0]["_el"], (x + w // 2, y + h // 2), 0.35)
        if how:
            out = {"ok": True, "window_id": hwnd, "title": title, "via": f"ui automation ({how})",
                   "mouse": "untouched"}
            if a.wait_change:
                out.update(_wait_change(hwnd, title, before_fg, a.wait_change))
            return out
    a.keys = "alt+left"
    return cmd_key(a)


# ── When the user is in the way ──────────────────────────────────────────────
# The user clicking elsewhere is normal, not a failure. winctl waits, tries
# once more, and then hands the agent a question for the user instead of an
# error, and flashes the agent's taskbar button so the user looks there.

ASK_BUSY = ("I want to continue in the window on the right, but you are using the mouse "
            "or keyboard. Shall I continue now?")
ASK_CLOSED = "The window I was working in was closed. Shall I open it again and continue?"
ASK_FRONT = ("Another window stays in front of the one I am working in (perhaps a dialog "
             "you are using). Shall I continue when you are done?")


class FLASHWINFO(ctypes.Structure):
    _fields_ = [("cbSize", wintypes.UINT), ("hwnd", wintypes.HWND), ("dwFlags", wintypes.DWORD),
                ("uCount", wintypes.UINT), ("dwTimeout", wintypes.DWORD)]


def nudge_agent(title: str | None = None) -> bool:
    """Flash the agent window's taskbar button until it is looked at (no focus theft)."""
    agent = agent_window(title)
    if not agent or is_front(agent):
        return False
    info = FLASHWINFO(ctypes.sizeof(FLASHWINFO), agent, 0x2 | 0xC, 0, 0)   # FLASHW_TRAY | TIMERNOFG
    return bool(user32.FlashWindowEx(ctypes.byref(info)) or True)


def _after_user(args) -> dict:
    """A command stopped by the user: wait for a pause, retry once, else ask."""
    try:
        wait_idle(quiet_ms=1200, max_s=8.0)
        return args.fn(args)
    except UserActive:
        pass
    except (LookupError, ValueError, OSError) as exc:
        return {"ok": False, "error": str(exc)}
    nudge_agent()
    return {"ok": False, "user_active": True, "blocked_by_user": True,
            "error": "the user kept using the mouse or keyboard; nothing was done",
            "ask_user": ASK_BUSY}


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

    s = sub.add_parser("find", help="controls by name and/or role, with their bounds")
    win(s)
    s.add_argument("--name", help="part of the name; case and accents ignored")
    s.add_argument("--role", help="link, button, edit, menuitem, tabitem, listitem, checkbox, text, ...")
    s.add_argument("--limit", type=int, default=15)
    s.add_argument("--all", action="store_true", help="every match off screen too (default: up to 5)")
    s.set_defaults(fn=cmd_find)

    s = sub.add_parser("read", help="the text and controls on screen, in reading order")
    win(s)
    s.add_argument("--limit", type=int, default=80, help="most lines (default 80)")
    s.add_argument("--chars", type=int, default=5000, help="most characters (default 5000)")
    s.add_argument("--all", action="store_true", help="in a browser, the tabs and toolbar too")
    s.set_defaults(fn=cmd_read)

    s = sub.add_parser("click", help="press a control: in the background by --name, else the mouse")
    win(s)
    g = s.add_mutually_exclusive_group(required=True)
    g.add_argument("--name", help="the control's name (part of it; case and accents ignored)")
    g.add_argument("--at", help="X,Y screen pixels")
    g.add_argument("--bounds", help="X,Y,W,H from a capture; clicks the centre")
    s.add_argument("--role", help="with --name: link, button, menuitem, ...")
    s.add_argument("--nth", type=int, default=1, help="with --name: the nth match in reading order")
    s.add_argument("--double", action="store_true")
    s.add_argument("--right", action="store_true")
    s.add_argument("--wait-change", type=float, default=0, help="seconds to wait for a new title or window")
    s.add_argument("--glide", type=float, default=0.45, help="seconds the pointer takes to get there")
    s.add_argument("--no-yield", action="store_true", help="act even while the user is using the mouse")
    s.add_argument("--real", action="store_true", help="with --name: the real mouse instead of the background")
    s.set_defaults(fn=cmd_click)

    s = sub.add_parser("type", help="type text (accents intact), optionally into a named field first")
    win(s)
    s.add_argument("text")
    s.add_argument("--name", help="the field to click first, e.g. Search")
    s.add_argument("--role", help="the field's role (default edit)")
    s.add_argument("--replace", action="store_true", help="select all in the field and overwrite")
    s.add_argument("--enter", action="store_true", help="press Enter after the text")
    s.add_argument("--wait-change", type=float, default=0)
    s.add_argument("--no-yield", action="store_true")
    s.add_argument("--real", action="store_true", help="click the field and type with the keyboard")
    s.set_defaults(fn=cmd_type)

    s = sub.add_parser("scroll", help="glide over the window and turn the wheel")
    win(s)
    g = s.add_mutually_exclusive_group(required=True)
    g.add_argument("--down", type=int)
    g.add_argument("--up", type=int)
    s.add_argument("--at", help="X,Y (default: the middle of the window)")
    s.add_argument("--glide", type=float, default=0.35)
    s.add_argument("--no-yield", action="store_true")
    s.add_argument("--real", action="store_true", help="the real mouse wheel instead of the background")
    s.set_defaults(fn=cmd_scroll)

    s = sub.add_parser("key", help="a key or combination to the window, e.g. alt+left")
    win(s)
    s.add_argument("keys")
    s.add_argument("--wait-change", type=float, default=0)
    s.add_argument("--no-yield", action="store_true")
    s.set_defaults(fn=cmd_key)

    s = sub.add_parser("back", help="the browser's Back button, in the background")
    win(s)
    s.add_argument("--wait-change", type=float, default=3)
    s.add_argument("--no-yield", action="store_true")
    s.add_argument("--real", action="store_true", help="press Alt+Left instead")
    s.set_defaults(fn=cmd_back)
    return p


def main(argv=None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    args = build_parser().parse_args(argv)
    try:
        out = args.fn(args)
    except UserActive:
        out = _after_user(args)
    except LookupError as exc:
        out = {"ok": False, "error": str(exc)}
        if "was closed" in str(exc):
            out.update(ask_user=ASK_CLOSED, blocked_by_user=True)
            nudge_agent()
    except (ValueError, OSError) as exc:
        out = {"ok": False, "error": str(exc)}
    if "would not come forward" in str(out.get("error", "")):
        out.update(ask_user=ASK_FRONT, blocked_by_user=True)
        nudge_agent()
    print(json.dumps(out, ensure_ascii=False))
    return 0 if out.get("ok") else 3


if __name__ == "__main__":
    raise SystemExit(main())
