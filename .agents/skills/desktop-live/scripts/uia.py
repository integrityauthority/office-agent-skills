# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""The parts of Windows UI Automation winctl needs, over ctypes (no comtypes).

Finds the controls of a window by their accessible name: the links and
buttons of a web page in Edge or Chrome, the ribbon of Office, the fields of
a dialog. Each hit has its role, name and screen rectangle, so a click needs
no screenshot. Everything runs in the caller's thread; one `Automation` per
process is enough.
"""
from __future__ import annotations

import ctypes
import time
import unicodedata
from ctypes import wintypes

ole32 = ctypes.OleDLL("ole32")
oleaut32 = ctypes.WinDLL("oleaut32")
oleaut32.SysAllocString.restype = ctypes.c_void_p
oleaut32.SysAllocString.argtypes = [wintypes.LPCWSTR]
oleaut32.SysFreeString.argtypes = [ctypes.c_void_p]

HRESULT = ctypes.c_long


class GUID(ctypes.Structure):
    _fields_ = [("d1", ctypes.c_ulong), ("d2", ctypes.c_ushort), ("d3", ctypes.c_ushort),
                ("d4", ctypes.c_ubyte * 8)]

    @classmethod
    def parse(cls, text: str) -> "GUID":
        g = cls()
        ole32.CLSIDFromString(wintypes.LPCWSTR(text), ctypes.byref(g))
        return g


class VARIANT(ctypes.Structure):
    _fields_ = [("vt", ctypes.c_ushort), ("r1", ctypes.c_ushort), ("r2", ctypes.c_ushort),
                ("r3", ctypes.c_ushort), ("val", ctypes.c_void_p), ("val2", ctypes.c_void_p)]


CLSID_CUIAutomation = "{FF48DBA4-60EF-4201-AA87-54103EEF594E}"
IID_IUIAutomation = "{30CBE57D-D9D0-452A-AB13-7AC5AC4825EE}"

TREE_DESCENDANTS = 4
UIA_NAME = 30005
UIA_CONTROL_TYPE = 30003
UIA_SCROLL_ITEM_PATTERN = 10017
PATTERN_INVOKE, PATTERN_VALUE, PATTERN_SCROLL, PATTERN_EXPAND = 10000, 10002, 10004, 10005
PATTERN_SELECTION_ITEM, PATTERN_TOGGLE, PATTERN_LEGACY = 10010, 10015, 10018
VT_BSTR, VT_I4 = 8, 3
MATCH_IGNORE_CASE, MATCH_SUBSTRING = 1, 2

ROLES = {
    50000: "button", 50001: "calendar", 50002: "checkbox", 50003: "combobox", 50004: "edit",
    50005: "link", 50006: "image", 50007: "listitem", 50008: "list", 50009: "menu",
    50010: "menubar", 50011: "menuitem", 50012: "progressbar", 50013: "radio", 50014: "scrollbar",
    50015: "slider", 50016: "spinner", 50017: "statusbar", 50018: "tab", 50019: "tabitem",
    50020: "text", 50021: "toolbar", 50022: "tooltip", 50023: "tree", 50024: "treeitem",
    50025: "custom", 50026: "group", 50027: "thumb", 50028: "datagrid", 50029: "dataitem",
    50030: "document", 50031: "splitbutton", 50032: "window", 50033: "pane", 50034: "header",
    50035: "headeritem", 50036: "table", 50037: "titlebar", 50038: "separator",
}
ROLE_IDS = {name: cid for cid, name in ROLES.items()}
ROLE_IDS.update({"hyperlink": 50005, "field": 50004, "textbox": 50004, "check": 50002,
                 "dropdown": 50003, "menu-item": 50011, "item": 50007})
# What a person clicks; `find` without --role looks at these first.
CLICKABLE = ("link", "button", "menuitem", "tabitem", "listitem", "checkbox", "radio",
             "combobox", "splitbutton", "treeitem", "edit", "dataitem", "headeritem")
# Window chrome a page-level search should not return (Edge's own Back button...)
# is told apart by position: it lies above the document.


def fold(text: str) -> str:
    """Case- and accent-insensitive form: 'Résumé' and 'resume' match."""
    text = unicodedata.normalize("NFKD", text or "")
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).casefold().split())


def _method(ptr, index: int, *argtypes):
    vtbl = ctypes.cast(ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    return ctypes.WINFUNCTYPE(HRESULT, ctypes.c_void_p, *argtypes)(vtbl[index])


def _call(ptr, index: int, argtypes: tuple, *args) -> None:
    hr = _method(ptr, index, *argtypes)(ptr, *args)
    if hr < 0:
        raise OSError(f"UI Automation call {index} failed: 0x{hr & 0xFFFFFFFF:08X}")


def _release(ptr) -> None:
    if ptr:
        _method(ptr, 2)(ptr)


class Element:
    """One IUIAutomationElement (released when collected)."""

    def __init__(self, ptr: int):
        self.ptr = ptr

    def __del__(self):
        try:
            _release(self.ptr)
        except Exception:  # pragma: no cover - interpreter shutdown
            pass

    def _bstr(self, index: int) -> str:
        out = ctypes.c_void_p()
        _call(self.ptr, index, (ctypes.POINTER(ctypes.c_void_p),), ctypes.byref(out))
        if not out.value:
            return ""
        try:
            return ctypes.wstring_at(out.value)
        finally:
            oleaut32.SysFreeString(out)

    def _int(self, index: int) -> int:
        out = ctypes.c_int()
        _call(self.ptr, index, (ctypes.POINTER(ctypes.c_int),), ctypes.byref(out))
        return out.value

    @property
    def name(self) -> str:
        return self._bstr(23)            # get_CurrentName

    @property
    def automation_id(self) -> str:
        return self._bstr(29)            # get_CurrentAutomationId

    @property
    def role(self) -> str:
        return ROLES.get(self._int(21), "other")   # get_CurrentControlType

    @property
    def offscreen(self) -> bool:
        return bool(self._int(38))       # get_CurrentIsOffscreen

    @property
    def rect(self) -> tuple[int, int, int, int]:
        r = wintypes.RECT()                # get_CurrentBoundingRectangle
        _call(self.ptr, 43, (ctypes.POINTER(wintypes.RECT),), ctypes.byref(r))
        return r.left, r.top, r.right, r.bottom

    def _pattern(self, pattern_id: int) -> int | None:
        pattern = ctypes.c_void_p()
        try:
            _call(self.ptr, 16, (ctypes.c_int, ctypes.POINTER(ctypes.c_void_p)),
                  pattern_id, ctypes.byref(pattern))                 # GetCurrentPattern
        except OSError:
            return None
        return pattern.value or None

    def _use(self, pattern_id: int, index: int, argtypes: tuple = (), *args) -> bool:
        """Call one method of a control pattern; False when the control lacks it."""
        pattern = self._pattern(pattern_id)
        if not pattern:
            return False
        try:
            _call(pattern, index, argtypes, *args)
            return True
        except OSError:
            return False
        finally:
            _release(pattern)

    def scroll_into_view(self) -> bool:
        return self._use(UIA_SCROLL_ITEM_PATTERN, 3)                 # ScrollItem::ScrollIntoView

    def act(self, web: bool = False) -> str | None:
        """Do what a click on this control does, without the mouse and without
        bringing its window forward. Returns the pattern used, or None when the
        control offers none (then only a real click will do).

        web: the control is in a Chromium browser (Edge, Chrome). There
        DoDefaultAction comes first for every role: Chromium's Invoke, Toggle
        and Select also bring the browser window forward, taking the focus
        from whatever the user is working in."""
        role = self.role
        if role == "checkbox":
            order = ("toggle", "invoke", "legacy")
        elif role in ("tabitem", "listitem", "radio", "treeitem", "dataitem"):
            order = ("select", "invoke", "legacy")
        elif role in ("combobox", "splitbutton", "menu"):
            order = ("expand", "invoke", "legacy")
        else:
            order = ("invoke", "legacy")
        if web:
            order = ("legacy",) + tuple(o for o in order if o != "legacy")
        calls = {"invoke": (PATTERN_INVOKE, 3), "toggle": (PATTERN_TOGGLE, 3),
                 "select": (PATTERN_SELECTION_ITEM, 3), "expand": (PATTERN_EXPAND, 3),
                 "legacy": (PATTERN_LEGACY, 4)}                     # LegacyIAccessible::DoDefaultAction
        for name in order:
            if self._use(*calls[name]):
                return name
        return None

    def value(self) -> str | None:
        """The text of a field (ValuePattern), or None when it has none."""
        pattern = self._pattern(PATTERN_VALUE)
        if not pattern:
            return None
        out = ctypes.c_void_p()
        try:
            _call(pattern, 4, (ctypes.POINTER(ctypes.c_void_p),), ctypes.byref(out))   # get_CurrentValue
            return ctypes.wstring_at(out.value) if out.value else ""
        except OSError:
            return None
        finally:
            if out.value:
                oleaut32.SysFreeString(out)
            _release(pattern)

    def set_value(self, text: str) -> bool:
        """Put text into a field (ValuePattern), replacing what was there."""
        pattern = self._pattern(PATTERN_VALUE)
        if not pattern:
            return False
        bstr = oleaut32.SysAllocString(text)
        try:
            _call(pattern, 3, (ctypes.c_void_p,), bstr)               # IUIAutomationValuePattern::SetValue
            return True
        except OSError:
            return False
        finally:
            oleaut32.SysFreeString(bstr)
            _release(pattern)

    def scroll(self, steps: int, down: bool = True, pause: float = 0.03) -> bool:
        """Scroll this container a small step at a time (ScrollPattern), so it reads as a smooth scroll."""
        pattern = self._pattern(PATTERN_SCROLL)
        if not pattern:
            return False
        try:
            for _ in range(steps):
                _call(pattern, 3, (ctypes.c_int, ctypes.c_int), 2, 4 if down else 1)   # Scroll(NoAmount, Small±)
                time.sleep(pause)
            return True
        except OSError:
            return False
        finally:
            _release(pattern)

    def find_all(self, condition: int) -> list["Element"]:
        array = ctypes.c_void_p()
        _call(self.ptr, 6, (ctypes.c_int, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)),
              TREE_DESCENDANTS, condition, ctypes.byref(array))       # FindAll
        if not array.value:
            return []
        try:
            n = ctypes.c_int()
            _call(array.value, 3, (ctypes.POINTER(ctypes.c_int),), ctypes.byref(n))   # get_Length
            out = []
            for i in range(n.value):
                el = ctypes.c_void_p()
                _call(array.value, 4, (ctypes.c_int, ctypes.POINTER(ctypes.c_void_p)), i, ctypes.byref(el))
                if el.value:
                    out.append(Element(el.value))
            return out
        finally:
            _release(array.value)


class Automation:
    def __init__(self):
        try:
            ole32.CoInitializeEx(None, 2)   # apartment-threaded
        except OSError:
            pass                            # already initialised in this thread
        ptr = ctypes.c_void_p()
        ole32.CoCreateInstance(ctypes.byref(GUID.parse(CLSID_CUIAutomation)), None, 1,
                               ctypes.byref(GUID.parse(IID_IUIAutomation)), ctypes.byref(ptr))
        self.ptr = ptr.value

    def window(self, hwnd: int) -> Element:
        el = ctypes.c_void_p()
        _call(self.ptr, 6, (wintypes.HWND, ctypes.POINTER(ctypes.c_void_p)), hwnd, ctypes.byref(el))
        if not el.value:
            raise LookupError("UI Automation has no element for this window")
        return Element(el.value)

    def element_at(self, x: int, y: int) -> Element | None:
        """The control at a screen point (ElementFromPoint), or None."""
        el = ctypes.c_void_p()
        _call(self.ptr, 7, (wintypes.POINT, ctypes.POINTER(ctypes.c_void_p)), wintypes.POINT(x, y),
              ctypes.byref(el))
        return Element(el.value) if el.value else None

    def _condition(self, index: int, argtypes: tuple, *args) -> int:
        cond = ctypes.c_void_p()
        _call(self.ptr, index, (*argtypes, ctypes.POINTER(ctypes.c_void_p)), *args, ctypes.byref(cond))
        return cond.value

    def name_contains(self, text: str) -> int:
        """Condition: the name contains text, case ignored (CreatePropertyConditionEx)."""
        var = VARIANT()
        var.vt = VT_BSTR
        var.val = oleaut32.SysAllocString(text)
        try:
            return self._condition(24, (ctypes.c_int, VARIANT, ctypes.c_int), UIA_NAME, var,
                                   MATCH_IGNORE_CASE | MATCH_SUBSTRING)
        finally:
            oleaut32.SysFreeString(var.val)

    def role_is(self, control_type: int) -> int:
        var = VARIANT()
        var.vt = VT_I4
        var.val = control_type
        return self._condition(23, (ctypes.c_int, VARIANT), UIA_CONTROL_TYPE, var)

    def true(self) -> int:
        return self._condition(21, ())

    def release(self, condition: int) -> None:
        _release(condition)
