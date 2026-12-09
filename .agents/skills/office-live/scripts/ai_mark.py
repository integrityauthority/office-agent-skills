# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Mark the text the agent writes into Office, so the user sees what to review.

Off unless the deployment turns it on:

    OFFICE_LIVE_MARK_AI=on            (1, true, yes or on)
    OFFICE_LIVE_MARK_COLOR=#0F9ED5    (optional, #RRGGBB)

Word, PowerPoint and Outlook drafts and meetings get a thick underline in that
colour and nothing else changes. Excel has neither a thick nor a coloured
underline, so a cell the agent wrote gets a double underline in the text's
own colour.

The model does not apply the mark; office_exec does, around every call.
begin() notes what each document the agent works on holds, end() marks what
was added in between. The user removes a mark by taking the underline off once
they have reviewed the text.

    Word        the call runs with Track Changes on, and every insertion it
                made is marked. A document that was not tracking goes back to
                that state with those changes accepted, unless the call itself
                turned tracking on.
    PowerPoint  the text of every shape (groups and table cells included) is
                compared before and after; the inserted characters are marked.
    Excel       SheetChange events name the cells written during the call.
    Outlook     new_mail, reply, forward and new_appointment put the mark on
                the text they insert.

Only documents the agent reached through attach, new_doc or open_doc are
watched, so a document the user is typing in elsewhere is left alone.
"""
from __future__ import annotations

import difflib
import os
import re
from collections import Counter

DEFAULT_COLOR = "#0F9ED5"

WD_UNDERLINE_THICK = 6
WD_REVISION_INSERT = 1
MSO_UNDERLINE_HEAVY = 4
MSO_GROUP = 6
XL_UNDERLINE_DOUBLE = -4119
XL_CELL_CONSTANTS = 2
XL_CELL_FORMULAS = -4123

_TRUE = {"1", "true", "yes", "on"}
_TRACKING_ON = re.compile(r"TrackRevisions\s*=\s*(True|1|-1)\b")


# --------------------------------------------------------------- settings ---

def enabled() -> bool:
    return os.environ.get("OFFICE_LIVE_MARK_AI", "").strip().lower() in _TRUE


def color() -> str:
    value = os.environ.get("OFFICE_LIVE_MARK_COLOR", "").strip()
    return value.upper() if re.fullmatch(r"#[0-9A-Fa-f]{6}", value) else DEFAULT_COLOR


def color_com(hex_color: str | None = None) -> int:
    """#RRGGBB as the BGR integer that COM colour properties take."""
    h = (hex_color or color()).lstrip("#")
    return int(h[0:2], 16) + int(h[2:4], 16) * 256 + int(h[4:6], 16) * 65536


def css() -> str:
    """The same mark in HTML. Outlook's editor reads the mso properties.

    No text-decoration-color: with it, Outlook's editor drew a second, thin
    underline in the text colour above the thick coloured one (checked on a
    live draft, 2026-12-02).

    Outlook's DARK editor still draws a thin text-coloured line under every
    underline, a plain Ctrl+U included (checked live, 2026-12-04): that is
    how the editor renders, not a second format, and taking the underline
    off once removes both. A highlight was tried in its place and dropped:
    the same underline everywhere is easier to recognise and to remove."""
    c = color()
    return f"text-decoration:underline;text-underline:thick;text-underline-color:{c}"


def describe() -> dict:
    return {"on": enabled(), "color": color(),
            "word_ppt_outlook": "thick underline in that colour",
            "excel": "double underline (Excel has no thick or coloured one)"}


def inserted_spans(old: str, new: str) -> list[tuple[int, int]]:
    """(start, length) runs of `new` that are not in `old`, counted from 0."""
    matcher = difflib.SequenceMatcher(None, old, new, autojunk=False)
    return [(j1, j2 - j1) for tag, _i1, _i2, j1, j2 in matcher.get_opcodes()
            if tag in ("insert", "replace") and j2 > j1]


# ------------------------------------------------------------------ state ---

# key -> (host, document), oldest first. Bounded: a long session reaches many
# documents, and each entry holds a COM reference that keeps a closed
# document's objects alive in Office.
_SEEN: dict[str, tuple[str, object]] = {}
MAX_SEEN = 32
MAX_XL_SINKS = 8
_WORD: dict[str, dict] = {}
_PPT: dict[str, dict] = {}
_XL_EVENTS: list = []                        # (sheet, address) during a call
_XL_SINKS: dict = {}                         # Excel window handle -> event sink
_NOTES: list[str] = []
_ACTIVE = False
_CODE = ""


def _key(doc) -> str:
    try:
        name = doc.FullName
    except Exception:
        name = None
    if not name:
        name = getattr(doc, "Name", "")
    return str(name).lower()


def see(host, doc):
    """A document the agent reached. Watched from now on; snapshotted at once
    when a call is running, so text written later in the same call counts."""
    if doc is None or host not in ("word", "ppt", "excel"):
        return
    if not enabled():
        return                                    # nothing to mark: keep nothing
    try:
        key = _key(doc)
    except Exception:
        return
    _SEEN.pop(key, None)                          # re-seen: now the newest
    _SEEN[key] = (host, doc)
    while len(_SEEN) > MAX_SEEN:
        _SEEN.pop(next(iter(_SEEN)))
    if host == "excel":
        try:
            watch_excel(doc.Application)
        except Exception:
            pass
    if _ACTIVE and enabled():
        try:
            _snapshot(host, key, doc)
        except Exception as error:
            _NOTES.append(f"{host} {key}: not watched ({error})")


def watch_excel(app):
    """Listen to SheetChange on this Excel. One listener per running Excel."""
    if not enabled():
        return
    try:
        handle = int(app.Hwnd)
    except Exception:
        return
    if handle in _XL_SINKS:
        return
    # An Excel that has quit leaves its sink behind: drop those first.
    for old, sink in list(_XL_SINKS.items()):
        try:
            sink.Hwnd
        except Exception:
            _XL_SINKS.pop(old, None)
    while len(_XL_SINKS) >= MAX_XL_SINKS:
        _XL_SINKS.pop(next(iter(_XL_SINKS)))
    import win32com.client
    _XL_SINKS[handle] = win32com.client.DispatchWithEvents(app, _ExcelEvents)


class _ExcelEvents:
    def OnSheetChange(self, sheet, target):
        if _ACTIVE:
            try:
                _XL_EVENTS.append((sheet, target.Address))
            except Exception:
                pass


def _snapshot(host, key, doc):
    if host == "word" and key not in _WORD:
        tracking = bool(doc.TrackRevisions)
        before = Counter(_rev_key(r) for r in _revisions(doc))
        if not tracking:
            doc.TrackRevisions = True
        _WORD[key] = {"doc": doc, "tracking": tracking, "before": before}
    elif host == "ppt" and key not in _PPT:
        _PPT[key] = {"doc": doc,
                     "before": {k: text for k, (_tr, text) in _ppt_ranges(doc).items()}}


def begin(code: str = "", namespace: dict | None = None):
    """A call is starting: note what every watched document it can reach holds.

    Noting costs: PowerPoint's text is read shape by shape, measured at 4-30 s
    per open deck (30 s for 111 slides). Doing it for every watched document
    before every call made an Outlook-only snippet take 40-60 s once a deck
    had been attached. With the snippet's namespace, reach() narrows it to
    what the code can touch; without one, everything is noted as before."""
    global _ACTIVE, _CODE
    _reset()
    if not enabled():
        return
    _ACTIVE, _CODE = True, code or ""
    targets = reach(code, namespace) if namespace is not None else None
    for key, (host, doc) in list(_SEEN.items()):
        if targets is not None and host not in targets and key not in targets:
            try:
                _key(doc)                         # still open? if not, forget it
            except Exception:
                _SEEN.pop(key, None)
            continue
        try:
            _snapshot(host, key, doc)
        except Exception:
            _SEEN.pop(key, None)                  # closed since, or gone


# ----------------------------------------------------------------- reach ---
#
# What a snippet can touch, read from its code and the objects its names hold
# in the persistent namespace. None means "cannot tell": note everything. A
# document reached in the call through attach, open_doc or new_doc is noted
# by see() at that moment anyway, before the code writes to it.

_OUR_MODULES = {"office", "outlook", "ai_mark", "office_kernel"}
_OPEN_DOORS = {"win32com", "pythoncom", "comtypes", "GetActiveObject", "GetObject",
               "Dispatch", "DispatchEx", "EnsureDispatch", "exec", "eval", "globals",
               "vars", "locals", "__import__", "importlib"}
_LIBRARIES = {"Word": "word", "PowerPoint": "ppt", "Excel": "excel", "Outlook": "outlook"}


def reach(code: str, namespace: dict) -> set | None:
    """Hosts ("word", "ppt", ...) and document keys the code can touch, or
    None when that cannot be told (then every watched document counts)."""
    import ast
    try:
        tree = ast.parse(code or "")
    except SyntaxError:
        return None
    found: set = set()
    names = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Name):
            names.add(node.id)
        elif isinstance(node, ast.Attribute) and node.attr in _OPEN_DOORS:
            return None
        elif isinstance(node, ast.Import):
            if any(a.name.split(".")[0] in _OPEN_DOORS | _OUR_MODULES for a in node.names):
                return None
        elif isinstance(node, ast.ImportFrom):
            if (node.module or "").split(".")[0] in _OPEN_DOORS | _OUR_MODULES:
                return None
    for name in names:
        if name in _OPEN_DOORS:
            return None
        if name in namespace:
            part = _reach_of(namespace[name])
            if part is None:
                return None
            found |= part
    return found


def _reach_of(value, depth=0) -> set | None:
    import types
    if value is None or isinstance(value, (str, bytes, int, float, bool, complex)):
        return set()
    if isinstance(value, types.ModuleType):
        root = value.__name__.split(".")[0]
        return None if root in _OPEN_DOORS | _OUR_MODULES else set()
    if hasattr(value, "_oleobj_"):
        return _com_reach(value)
    if isinstance(value, (list, tuple, set, frozenset, dict)):
        if depth >= 2:
            return None
        items = list(value.values() if isinstance(value, dict) else value)
        if len(items) > 50:
            return None
        found = set()
        for item in items:
            part = _reach_of(item, depth + 1)
            if part is None:
                return None
            found |= part
        return found
    module = getattr(value, "__module__", None) or getattr(type(value), "__module__", None)
    if module in _OUR_MODULES:
        return set()            # a helper (it reaches documents through see()),
                                # or an Outlook wrapper (_Guarded / _Composed)
    if isinstance(value, (types.FunctionType, types.MethodType, type)):
        return None             # defined by the model: could touch anything
    kind = type(value)
    if kind.__module__ == "builtins":
        import builtins
        # a class the model defined in a snippet also says "builtins"
        return set() if getattr(builtins, kind.__name__, None) is kind else None
    if kind.__module__.split(".")[0] in ("datetime", "decimal", "fractions", "re",
                                         "pathlib", "collections", "json"):
        return set()
    return None


def _typelib(obj) -> str | None:
    try:
        return obj._oleobj_.GetTypeInfo().GetContainingTypeLib()[0].GetDocumentation(-1)[0]
    except Exception:
        return None


def _com_reach(obj) -> set | None:
    """The document (or else the host) a COM object belongs to. Walks up
    .Parent: a TextRange2 is a shared Office object, its shape is PowerPoint's."""
    host = None
    for _ in range(8):
        if host is None:
            host = _LIBRARIES.get(_typelib(obj))
            if host in ("outlook", "excel"):
                return {host}
        if host == "ppt" and _has(obj, "Slides") and _has(obj, "FullName"):
            return {_key(obj)}
        if host == "word" and _has(obj, "TrackRevisions"):
            return {_key(obj)}
        try:
            parent = obj.Parent
        except Exception:
            break
        if parent is None or not hasattr(parent, "_oleobj_"):
            break
        obj = parent
    return {host} if host else None


def end():
    """A call ended (well or not): mark what it added. Never raises.

    Returns {"word": n, "ppt": n, "excel": n, "notes": [...]} with only the
    non-empty entries, or None when nothing was marked."""
    global _ACTIVE
    if not _ACTIVE:
        return None
    counts = Counter()
    try:
        try:
            import pythoncom
            pythoncom.PumpWaitingMessages()       # deliver queued Excel events
        except Exception:
            pass
        for host, states, finish in (("word", _WORD, _end_word),
                                     ("ppt", _PPT, _end_ppt)):
            for key, state in states.items():
                if not _alive(state["doc"]):       # the call closed it
                    _SEEN.pop(key, None)
                    continue
                try:
                    counts[host] += finish(state)
                except Exception as error:
                    _NOTES.append(f"{host} {key}: {error}")
        try:
            counts["excel"] += _end_excel()
        except Exception as error:
            _NOTES.append(f"excel: {error}")
    finally:
        _ACTIVE = False
        notes = list(_NOTES)
        _reset()
    summary = {k: v for k, v in counts.items() if v}
    if notes:
        summary["notes"] = notes
    return summary or None


def _alive(doc) -> bool:
    try:
        doc.Name
        # A closed presentation still answers Name; its slides do not.
        if hasattr(doc, "Slides"):
            doc.Slides.Count
        return True
    except Exception:
        return False


def _reset():
    _WORD.clear()
    _PPT.clear()
    _XL_EVENTS.clear()
    _NOTES.clear()


# ------------------------------------------------------------------- Word ---

def _revisions(doc):
    """The document's revisions, in document order.

    Read through the collection's enumerator over raw IDispatch when it can
    be: Revisions.Item(i) walks the list from the start every time, so a loop
    over it is quadratic — 31.8 s for 151 revisions against 0.8 s enumerated
    (measured). A report written with tracking on has hundreds, and the loop
    ran before and after every call: about 70 s a call in a live session."""
    ole = getattr(doc, "_oleobj_", None)
    if ole is not None:
        try:
            return _revisions_raw(ole)
        except Exception:
            pass
    revs = doc.Revisions
    return [revs.Item(i) for i in range(1, revs.Count + 1)]


def _revisions_raw(doc_ole):
    import pythoncom
    revs = _get(doc_ole, "doc", "Revisions")
    enum = revs.InvokeTypes(-4, 0, pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD,
                            (13, 10), ())                # _NewEnum
    enum = enum.QueryInterface(pythoncom.IID_IEnumVARIANT)
    out = []
    while True:
        chunk = enum.Next(64)
        if not chunk:
            return out
        out.extend(_RawRevision(r) for r in chunk)


class _RawRevision:
    """A Word Revision read over raw IDispatch (see _revisions)."""
    __slots__ = ("ole",)

    def __init__(self, ole):
        self.ole = ole

    @property
    def Type(self):
        return _get(self.ole, "rev", "Type")

    @property
    def Author(self):
        return _get(self.ole, "rev", "Author")

    @property
    def Date(self):
        return _get(self.ole, "rev", "Date")

    @property
    def Range(self):
        import win32com.client
        return win32com.client.Dispatch(_get(self.ole, "rev", "Range"))

    def text(self):
        return _get(_get(self.ole, "rev", "Range"), "rng", "Text")

    def Accept(self):
        _get(self.ole, "rev", "Accept")


def _rev_key(rev):
    # The revision time has whole minutes only, so it cannot tell this call's
    # changes from the user's of a minute ago: compare the sets instead.
    text = rev.text() if isinstance(rev, _RawRevision) else rev.Range.Text
    return (int(rev.Type), str(rev.Author), str(rev.Date), text or "")


def _end_word(state) -> int:
    doc = state["doc"]
    before = Counter(state["before"])
    new = []
    for rev in _revisions(doc):
        key = _rev_key(rev)
        if before[key] > 0:
            before[key] -= 1
        else:
            new.append((key, rev))
    inserts = [rev for key, rev in new if key[0] == WD_REVISION_INSERT]
    keep_tracking = state["tracking"] or bool(_TRACKING_ON.search(_CODE))

    # Formatting applied with tracking off is not a revision of its own; the
    # insertion stays one the user can still accept or reject.
    doc.TrackRevisions = False
    for rev in inserts:
        mark_word(rev.Range)

    if keep_tracking:
        doc.TrackRevisions = True
    else:
        pending = Counter(key for key, _rev in new)
        for rev in reversed(_revisions(doc)):
            key = _rev_key(rev)
            if pending[key] > 0:
                pending[key] -= 1
                rev.Accept()
    return len(inserts)


def mark_word(rng):
    rng.Font.Underline = WD_UNDERLINE_THICK
    rng.Font.UnderlineColor = color_com()


def mark_outlook(rng):
    """The mark on a Word range of an Outlook item's editor: the same
    underline as in Word, applied after the item's links (their own style
    would otherwise replace it)."""
    mark_word(rng)


# ------------------------------------------------------------- PowerPoint ---

def _ppt_ranges(pres) -> dict:
    """{(slide id, shape id[, row, col]): (TextRange2, text)} for every text
    in the deck. Read over raw IDispatch when it can be: pywin32's dynamic
    objects look every name up again and build type info for each new
    object, 10.7 ms a shape against 3.7 ms raw (measured on a 111-slide deck,
    30 s for the whole of it before)."""
    ole = getattr(pres, "_oleobj_", None)
    if ole is not None:
        try:
            return _ppt_ranges_raw(ole)
        except Exception:
            pass
    return _ppt_ranges_dynamic(pres)


_DISPIDS: dict = {}


def _get(obj, role, name, *args):
    """obj.name(*args) on a raw IDispatch. DISPIDs are fixed per interface, so
    they are cached by the object's role in the walk (a Shape, a TextRange2)."""
    import pythoncom
    dispid = _DISPIDS.get((role, name))
    if dispid is None:
        dispid = _DISPIDS[(role, name)] = obj.GetIDsOfNames(name)
    return obj.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD,
                      True, *args)


def _ppt_ranges_raw(pres) -> dict:
    out = {}
    slides = _get(pres, "pres", "Slides")
    for s in range(1, _get(slides, "slides", "Count") + 1):
        slide = _get(slides, "slides", "Item", s)
        _shape_ranges_raw(_get(slide, "slide", "Shapes"), "shapes",
                          (int(_get(slide, "slide", "SlideID")),), out)
    return out


def _shape_ranges_raw(shapes, role, prefix, out):
    for i in range(1, _get(shapes, role, "Count") + 1):
        shape = _get(shapes, role, "Item", i)
        key = prefix + (int(_get(shape, "shape", "Id")),)
        try:
            if int(_get(shape, "shape", "Type")) == MSO_GROUP:
                _shape_ranges_raw(_get(shape, "shape", "GroupItems"), "group", key, out)
                continue
        except Exception:
            pass
        try:
            if _get(shape, "shape", "HasTable"):
                table = _get(shape, "shape", "Table")
                rows = _get(_get(table, "table", "Rows"), "rows", "Count")
                cols = _get(_get(table, "table", "Columns"), "cols", "Count")
                for r in range(1, rows + 1):
                    for c in range(1, cols + 1):
                        cell = _get(_get(table, "table", "Cell", r, c), "cell", "Shape")
                        text_range = _get(_get(cell, "shape", "TextFrame2"), "tf2", "TextRange")
                        out[key + (r, c)] = (text_range, _get(text_range, "tr", "Text") or "")
                continue
        except Exception:
            pass
        try:
            if _get(shape, "shape", "HasTextFrame"):
                text_range = _get(_get(shape, "shape", "TextFrame2"), "tf2", "TextRange")
                out[key] = (text_range, _get(text_range, "tr", "Text") or "")
        except Exception:
            pass


def _ppt_ranges_dynamic(pres) -> dict:
    out = {}
    slides = pres.Slides
    for s in range(1, slides.Count + 1):
        slide = slides.Item(s)
        _shape_ranges(slide.Shapes, (int(slide.SlideID),), out)
    return out


def _shape_ranges(shapes, prefix, out):
    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)
        key = prefix + (int(shape.Id),)
        try:
            if int(shape.Type) == MSO_GROUP:
                _shape_ranges(shape.GroupItems, key, out)
                continue
        except Exception:
            pass
        try:
            if shape.HasTable:
                table = shape.Table
                for r in range(1, table.Rows.Count + 1):
                    for c in range(1, table.Columns.Count + 1):
                        text_range = table.Cell(r, c).Shape.TextFrame2.TextRange
                        out[key + (r, c)] = (text_range, text_range.Text or "")
                continue
        except Exception:
            pass
        try:
            if shape.HasTextFrame:
                text_range = shape.TextFrame2.TextRange
                out[key] = (text_range, text_range.Text or "")
        except Exception:
            pass


def _characters(text_range, start, length):
    """TextRange2.Characters(start, length). Late-bound COM cannot call a
    property that takes arguments, so fall back to a raw property get."""
    try:
        return text_range.Characters(start, length)
    except Exception:
        import pythoncom
        import win32com.client
        ole = text_range._oleobj_
        dispid = ole.GetIDsOfNames("Characters")
        return win32com.client.Dispatch(
            ole.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True, start, length))


def _end_ppt(state) -> int:
    before = state["before"]
    marked = 0
    for key, (text_range, text) in _ppt_ranges(state["doc"]).items():
        old = before.get(key, "")
        if text == old:
            continue
        if not hasattr(text_range, "_oleobj_") and type(text_range).__name__ == "PyIDispatch":
            import win32com.client
            text_range = win32com.client.Dispatch(text_range)   # from the raw walk
        for start, length in inserted_spans(old, text):
            mark_ppt(_characters(text_range, start + 1, length))
            marked += 1
    return marked


def mark_ppt(text_range):
    text_range.Font.UnderlineStyle = MSO_UNDERLINE_HEAVY
    text_range.Font.UnderlineColor.RGB = color_com()


# ------------------------------------------------------------------ Excel ---

def _filled(rng):
    """The non-empty cells of `rng`. SpecialCells on a single cell would search
    the whole sheet, so one cell is checked directly."""
    try:
        single = int(rng.Count) == 1
    except Exception:
        single = False
    if single:
        return [rng] if rng.Value not in (None, "") else []
    parts = []
    for kind in (XL_CELL_CONSTANTS, XL_CELL_FORMULAS):
        try:
            parts.append(rng.SpecialCells(kind))
        except Exception:                          # "No cells were found."
            pass
    return parts


def _end_excel() -> int:
    watched = {key for key, (host, _doc) in _SEEN.items() if host == "excel"}
    done, marked = set(), 0
    for sheet, address in _XL_EVENTS:
        try:
            book = _key(sheet.Parent)
            ident = (book, sheet.Name, address)
        except Exception:
            continue
        if book not in watched or ident in done:
            continue
        done.add(ident)
        for part in _filled(sheet.Range(address)):
            part.Font.Underline = XL_UNDERLINE_DOUBLE
            marked += 1
    return marked


# -------------------------------------------------------------- by hand ---

def _has(obj, name) -> bool:
    try:
        getattr(obj, name)
        return True
    except Exception:
        return False


def mark(target) -> str:
    """Mark one range by hand: a Word Range (also an Outlook draft's
    WordEditor range), a PowerPoint TextRange2 or an Excel Range. For text
    the automatic marking cannot see. Returns which kind it marked."""
    if type(target).__name__ == "_Guarded":         # reached through an Outlook item
        mark_outlook(object.__getattribute__(target, "_o"))
        return "outlook"
    if _has(target, "Address"):
        target.Font.Underline = XL_UNDERLINE_DOUBLE
        return "excel"
    if _has(target.Font, "UnderlineStyle"):
        mark_ppt(target)
        return "ppt"
    mark_word(target)
    return "word"
