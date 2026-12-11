# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Drive the live Microsoft Office applications on Windows over COM.

Every command prints exactly one JSON object and exits 0 on success, 1 on
failure:

    {"ok": true,  "data": ...}
    {"ok": false, "error": "...", "hint": "..."}

Design notes for whoever maintains this:

* We only ever ATTACH to a running application (GetActiveObject). Starting
  Office behind the user's back is how an agent ends up editing a document
  nobody is looking at, so --launch has to be asked for explicitly.
* `exec` is deliberately the escape hatch. Five typed commands cover the
  common cases; everything else is COM code written by the caller, with
  `app` and `doc` already in scope. That is far more useful than fifty
  half-typed wrappers.
* Word revision tracking is never turned off here. `track off` exists
  because a human may ask for it, but no write path touches it.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import shutil
import sys

import ai_mark

HOSTS = {
    "word": ("Word.Application", "Documents"),
    "excel": ("Excel.Application", "Workbooks"),
    "ppt": ("PowerPoint.Application", "Presentations"),
}

# COM HRESULTs worth translating into something a reader can act on.
_MK_E_UNAVAILABLE = -2147221021
_CALL_REJECTED = -2147418111


class OfficeError(RuntimeError):
    """Raised by the library API; the CLI turns it into a JSON error object."""

    def __init__(self, message, hint=""):
        super().__init__(message)
        self.hint = hint


def com_date(value):
    """The form a date must take to land on the intended wall clock over COM.

    pywin32 converts every datetime it sends — naive or aware — to UTC, while
    Office stores the number it receives as LOCAL wall-clock time. Measured on
    a CET machine: an Outlook meeting set for 10:00 came out at 09:00, and an
    Excel deadline at midnight landed on 23:00 THE DAY BEFORE. Labelling the
    local wall clock as UTC makes pywin32 pass it through unchanged, in summer
    and winter time alike.

        ws.Range("B2").Value = com_date("2026-11-13")          # midnight, same day
        appt.Start = com_date(datetime(2026, 11, 13, 10, 0))   # 10:00 local

    Reading needs no help: values come back as the local wall clock (tagged
    "GMT"); drop the tzinfo and use them as they are.
    """
    if isinstance(value, str):
        value = _dt.datetime.fromisoformat(value)
    if isinstance(value, _dt.date) and not isinstance(value, _dt.datetime):
        value = _dt.datetime(value.year, value.month, value.day)
    if value.tzinfo is not None:
        value = value.astimezone().replace(tzinfo=None)   # to local wall clock
    return value.replace(tzinfo=_dt.timezone.utc)


def _prefer_note():
    """Steer an agent inside Hermes back to the plugin's tools.

    Hermes hands HERMES_HOME to every terminal command. When that is set and
    the office-connector plugin is installed, an agent calling this CLI through
    `terminal` has skipped office_exec — usually because a shell recipe was the
    first thing it saw. The command still runs (the CLI is the fallback for
    agents without the plugin), but the answer says where to go next.
    """
    home = os.environ.get("HERMES_HOME", "").strip()
    if not home or not os.path.isdir(os.path.join(home, "plugins", "office-connector")):
        return None
    return ("you are inside Hermes with the office-connector plugin: use the "
            "office_exec / office_status tools instead of running office.py "
            "through the terminal - same helpers, one warm COM connection, a "
            "namespace that persists between calls")


def emit(payload, code=0):
    """Print exactly one JSON object and exit — every CLI answer goes here."""
    note = _prefer_note()
    if note:
        payload = dict(payload, prefer=note)
    # A pipe on Windows defaults to the ANSI code page (cp1252), which cannot
    # write ő or ű: every answer naming a Central European document or mail failed
    # with UnicodeEncodeError when an agent ran this from its terminal.
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):
        pass
    print(json.dumps(payload, ensure_ascii=False))
    sys.exit(code)


def out(data):
    emit({"ok": True, "data": data})


def fail(error, hint=""):
    emit({"ok": False, "error": str(error), "hint": hint}, 1)


class Pair(tuple):
    """(app, doc), as attach, new_doc and open_doc return it, that also
    answers as the document. `app, doc = new_doc("word")` unpacks as always;
    `doc = new_doc("word"); doc.Content` - a common slip, an AttributeError
    on a tuple until now - reaches the document as well."""
    __slots__ = ()

    def __new__(cls, app, doc):
        return super().__new__(cls, (app, doc))

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        doc = tuple.__getitem__(self, 1)
        if doc is None:
            raise OfficeError("no document is open in this application",
                              "open one: app, doc = open_doc(host, path), or new_doc(host)")
        return getattr(doc, name)

    def __setattr__(self, name, value):
        setattr(tuple.__getitem__(self, 1), name, value)


def attach(host, name=None, launch=False):
    """Library entry point. Returns (app, doc) for 'word'/'excel'/'ppt'.

    Import this from inside execute_code when you want to drive COM directly:

        import sys; sys.path.insert(0, r"<skill>/scripts")
        from office import attach
        app, doc = attach("word")

    attach("outlook") returns (app, namespace) instead — Outlook has no
    documents — both wrapped so that nothing can send, save or delete; see
    outlook.py.

    Raises OfficeError with an actionable .hint on every failure.
    """
    if host == "outlook":
        import outlook
        return outlook.attach_outlook()
    if host not in HOSTS:
        raise OfficeError(f"unknown host {host!r}",
                          f"expected one of {list(HOSTS) + ['outlook']}")
    app = get_app(host, launch=launch)
    doc = pick(app, host, name)
    ai_mark.see(host, doc)
    return Pair(app, doc)


def _pywin32_paths():
    """The directories pywin32's .pth would have added, found without importing.

    pywin32 ships a .pth that puts ``win32``, ``win32\\lib`` and ``Pythonwin``
    on sys.path. Python only honours a .pth through the ``site`` module, so an
    interpreter started isolated (``-S`` / ``-I``, which some sandboxes use)
    skips it. The failure that causes is confusing: ``import pythoncom``
    SUCCEEDS, because pythoncom.py sits in site-packages itself, and then its
    very first line — ``import pywintypes`` — raises ModuleNotFoundError,
    because pywintypes lives in ``win32\\lib``.

    find_spec locates the package without executing it, which matters: we
    cannot import win32com to ask where it is, since that import is the one
    blowing up.
    """
    import importlib.util
    try:
        spec = importlib.util.find_spec("win32com")
    except (ImportError, ValueError):
        return []
    if not spec or not spec.origin:
        return []
    site_packages = os.path.dirname(os.path.dirname(spec.origin))
    found = []
    for sub in ("win32", os.path.join("win32", "lib"), "Pythonwin"):
        candidate = os.path.join(site_packages, sub)
        if os.path.isdir(candidate):
            found.append(candidate)
    return found


def _win32():
    try:
        import win32com.client  # noqa
        return win32com.client
    except ImportError:
        # Repair the sys.path the .pth should have set up, then retry once.
        missing = [p for p in _pywin32_paths() if p not in sys.path]
        if missing:
            sys.path.extend(missing)
            try:
                import win32com.client  # noqa
                return win32com.client
            except ImportError as second:
                first = second
        installed = bool(_pywin32_paths())
        if installed:
            raise OfficeError(
                f"pywin32 is installed but could not be imported: {first}",
                "This interpreter skipped pywin32's .pth file (typical of an "
                "isolated run), so site-packages\\win32\\lib was not on "
                "sys.path. That is repaired automatically, so if you are "
                "reading this the install itself is broken — reinstall "
                "pywin32 into the interpreter that is running this script.")
        raise OfficeError(
            f"pywin32 is not installed: {first}",
            "COM needs native Windows Python in the user's interactive "
            "session. If this is WSL or a container, the COM route is not "
            "available at all — say so instead of retrying.")


EARLY_BINDING = None          # None = not attempted yet, True/False = result
_BINDING_NOTE = ""
_CACHE_PURGED = False


def _purge_gen_py(w):
    """Delete the makepy cache so the next EnsureDispatch regenerates it.

    The cache corrupts in practice — a half-written module then raises
    "module ... has no attribute 'CLSIDToClassMap'" forever after. It lives
    under %TEMP% and is pure cache, so deleting it is safe and self-healing.
    """
    import importlib
    import shutil
    shutil.rmtree(w.gencache.GetGeneratePath(), ignore_errors=True)
    importlib.reload(w.gencache)


def _early_bind(w, obj):
    """Re-wrap a dynamic-dispatch COM object with makepy early binding.

    Dynamic dispatch silently MISBINDS named arguments: Find.Execute(Replace=2)
    runs a plain find, returns True, and replaces NOTHING. Early binding maps
    parameter names through the type library, which fixes it.

    Falling back to the dynamic object QUIETLY is how that bug came back after
    the cache corrupted, so we now purge-and-retry once, then record the result
    in EARLY_BINDING for `status` to report loudly.
    """
    global EARLY_BINDING, _BINDING_NOTE, _CACHE_PURGED
    try:
        bound = w.gencache.EnsureDispatch(obj)
        EARLY_BINDING = True
        return bound
    except Exception:
        if not _CACHE_PURGED:
            _CACHE_PURGED = True
            try:
                _purge_gen_py(w)
                bound = w.gencache.EnsureDispatch(obj)
                EARLY_BINDING = True
                _BINDING_NOTE = "gen_py cache was corrupt; rebuilt automatically"
                return bound
            except Exception as second:
                first = second
        EARLY_BINDING = False
        _BINDING_NOTE = (
            "early binding UNAVAILABLE (%s: %s). Find.Execute(Replace=2) "
            "silently replaces NOTHING in this mode - verify every write, or "
            "fix pywin32 (its bitness must match Office) before editing."
            % (type(first).__name__, first))
        return obj


def binding_status():
    """What binding mode COM is actually running in, for status/preflight."""
    return {"early_binding": EARLY_BINDING, "note": _BINDING_NOTE}


def get_app(host, launch=False):
    w = _win32()
    prog, _ = HOSTS[host]
    try:
        return _early_bind(w, w.GetActiveObject(prog))
    except OfficeError:
        raise
    except Exception as e:
        code = getattr(e, "hresult", None) or (e.args[0] if e.args else None)
        if launch:
            try:
                app = _early_bind(w, w.Dispatch(prog))
                app.Visible = True
                _LAUNCHED.add(host)
                return app
            except Exception as e2:
                raise OfficeError(f"could not start {prog}: {e2}")
        if code == _MK_E_UNAVAILABLE:
            raise OfficeError(
                f"{prog} is not reachable over COM",
                "Either the app is closed, or it is running with NO document "
                "open — Office only registers itself once a document is "
                "loaded. If the user asked you to open Word or Excel, call "
                "new_doc or open_doc with launch=True. Do not launch an app "
                "they did not ask for.")
        raise OfficeError(f"could not attach to {prog}: {e}")


def collection(app, host):
    return getattr(app, HOSTS[host][1])


def pick(app, host, name=None):
    """Return the named document, or the active one when name is None."""
    coll = collection(app, host)
    if coll.Count == 0:
        raise OfficeError(
            f"{host}: no open document",
            "The application is running but empty. Ask the user which file "
            "to open.")
    if name:
        wanted = name.lower()
        hits = [d for d in coll if wanted in d.Name.lower()]
        if not hits:
            names = [d.Name for d in coll]
            raise OfficeError(f"no open {host} document matches {name!r}",
                              f"open documents: {names}")
        if len(hits) > 1:
            raise OfficeError(f"{name!r} is ambiguous",
                              f"matches: {[d.Name for d in hits]}")
        return hits[0]
    if host == "word":
        return app.ActiveDocument
    if host == "excel":
        return app.ActiveWorkbook
    return app.ActivePresentation


# ------------------------------------------------------ opening and closing ---
#
# The blanket ban on Close/SaveAs protects the documents the USER has open. It
# was wrong about the ones we open ourselves: an agent that opens a file to
# read it should close it afterwards, and a workbook it just created has to be
# saved somewhere. Refusing both left the agent fighting the tool and falling
# back to hand-written COM.
#
# So ownership is tracked instead. These helpers may touch what this process
# opened or created; everything else stays the user's.

_OWNED = set()
# Hosts this process started (new_doc/open_doc with launch=True): when the last
# document is closed, close_doc quits the app too, so no empty window is left.
_LAUNCHED = set()
# host -> key of the unsaved document new_doc created and a later snippet has
# not successfully written yet. The next new_doc returns that document.
_UNFINISHED = {}
# hosts touched by new_doc during the snippet that is running now.
_TOUCHED = set()


def _doc_key(doc):
    try:
        name = doc.FullName
    except Exception:
        name = None
    if not name:
        name = getattr(doc, "Name", "")
    return str(name).lower()


def owned(doc):
    """True when this process opened or created the document."""
    return _doc_key(doc) in _OWNED


def _show_app(app):
    """Bring the application up if needed. Never the reverse.

    open_doc/new_doc attach to the user's RUNNING instance, so an earlier
    version that honoured visible=False by setting app.Visible = False hid the
    user's entire Excel or Word — every workbook they had open — to keep one
    background file out of sight. Visibility is per DOCUMENT now; the
    application's own Visible is only ever raised, never lowered.
    """
    try:
        if not app.Visible:
            app.Visible = True
    except Exception:
        pass


def _set_window_visible(doc, visible):
    try:
        doc.Windows(1).Visible = visible
    except Exception:
        pass


# msoAutomationSecurityForceDisable. A file opened from code is opened with its
# macros (and Auto_Open / Document_Open) disabled; Office's default for
# programmatic opens is to ENABLE them, without the warning bar a user gets.
_MSO_FORCE_DISABLE = 3


class macros_disabled:
    """`with macros_disabled(app): app.Documents.Open(...)` - the application's
    AutomationSecurity is ForceDisable inside the block and restored after,
    also when the open fails. An application without the property (or one
    that refuses it) is left as it is."""

    def __init__(self, app):
        self.app, self.previous = app, None

    def __enter__(self):
        try:
            self.previous = self.app.AutomationSecurity
            self.app.AutomationSecurity = _MSO_FORCE_DISABLE
        except Exception:
            self.previous = None
        return self

    def __exit__(self, *exc):
        if self.previous is not None:
            try:
                self.app.AutomationSecurity = self.previous
            except Exception:
                pass
        return False


def open_doc(host, path, visible=True, launch=False):
    """Open a file and remember we opened it, so close_doc may close it later.

    visible=False keeps the DOCUMENT out of sight (Word: an invisible document,
    PowerPoint: no window, Excel: a hidden workbook window). The application
    itself is never hidden. For merely reading a closed .xlsx, openpyxl is the
    better tool — no window at all, and about seventy times faster.

    Macros in the file do not run: it is opened with AutomationSecurity set
    to ForceDisable, and the previous setting is restored afterwards.

    Use this instead of the raw Documents.Open(...): the raw call works, but
    it opens with macros enabled, the document is then indistinguishable from
    one the user had open, and close_doc will rightly refuse it.
    """
    path = os.path.abspath(path)
    if not os.path.isfile(path):
        raise OfficeError(f"no such file: {path}",
                          "give an absolute path to an existing file")
    app = get_app(host, launch=launch)
    coll = collection(app, host)
    with macros_disabled(app):
        if host == "word":
            doc = coll.Open(FileName=path, Visible=visible)
        elif host == "ppt":
            doc = coll.Open(FileName=path, WithWindow=visible)
        else:
            doc = coll.Open(Filename=path)
    if host == "excel" and not visible:
        _set_window_visible(doc, False)
    if visible:
        _show_app(app)
    _OWNED.add(_doc_key(doc))
    ai_mark.see(host, doc)
    return Pair(app, doc)


def _unsaved(doc):
    try:
        return not doc.Path
    except Exception:
        return False


def _open_by_key(app, host, key):
    for doc in collection(app, host):
        try:
            if _doc_key(doc) == key and _unsaved(doc):
                return doc
        except Exception:
            continue
    return None


# Hungarian ő and ű written as their Latin-1 look-alikes. A local model wrote
# a whole mail with "Elõzetes", "fejlesztésû", "minôsítô" (2026-12-11) and then
# spent a dozen calls finding and replacing them one by one. õ and û are never
# Hungarian; ô is, in a Hungarian text, only a slip when there is no real ő.
# Text with letters Hungarian does not use (ã, ç, è, ñ ...) is left alone.
_HU_LETTERS = set("áéíóöúüőűÁÉÍÓÖÚÜŐŰ")
_NOT_HUNGARIAN = set("ãâàçèêëîïñœùÃÂÀÇÈÊËÎÏÑŒÙ")
_HU_LOOKALIKES = str.maketrans("õûÕÛ", "őűŐŰ")
_HU_CIRCUMFLEX = str.maketrans("ôÔ", "őŐ")
# Han, kana and hangul inside a Hungarian text: a token from another language
# (the same mail had "诸如" in the middle of a sentence).
_CJK = re.compile(r"[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af\uf900-\ufaff]+")
_TEXT_NOTES = {"lookalikes": 0, "cjk": []}


def fix_text(text):
    """The text a helper is about to write into a document or mail, with
    Hungarian ő/ű restored where the model wrote õ/ô/û. Anything else is
    returned unchanged. What changed, and any CJK characters left in a
    Hungarian text, is reported in the call's "fixed" list."""
    if not isinstance(text, str) or not text:
        return text
    if sum(ch in _HU_LETTERS for ch in text) < 3 or any(ch in _NOT_HUNGARIAN for ch in text):
        return text
    fixed = text.translate(_HU_LOOKALIKES)
    if "ő" not in text and "Ő" not in text:
        fixed = fixed.translate(_HU_CIRCUMFLEX)
    _TEXT_NOTES["lookalikes"] += sum(a != b for a, b in zip(text, fixed))
    for run in _CJK.findall(fixed):
        if run not in _TEXT_NOTES["cjk"]:
            _TEXT_NOTES["cjk"].append(run)
    return fixed


def text_notes():
    """What fix_text did during this snippet, as "fixed" notes; then forgotten."""
    notes = []
    if _TEXT_NOTES["lookalikes"]:
        notes.append(f"{_TEXT_NOTES['lookalikes']} Hungarian letter(s) written as õ/ô/û were "
                     "written as ő/ű. Write ő and ű themselves.")
    if _TEXT_NOTES["cjk"]:
        runs = ", ".join(repr(r) for r in _TEXT_NOTES["cjk"][:5])
        notes.append(f"the Hungarian text contains {runs}: not Hungarian. Replace it with "
                     "the Hungarian word (replace_all) before the user reviews it.")
    _TEXT_NOTES["lookalikes"] = 0
    _TEXT_NOTES["cjk"] = []
    return notes


def begin_exec(code="", namespace=None):
    """A snippet is starting. Forget which hosts it has called new_doc for,
    and note what the watched documents it can reach hold, so the new text
    can be marked (ai_mark; off unless the deployment turns it on).
    `namespace` is the one the snippet runs in; without it every watched
    document is noted."""
    _TOUCHED.clear()
    text_notes()
    ai_mark.begin(code, namespace)


def finish_exec(ok):
    """A snippet ended. Success does not forget the unsaved document.

    The model often opens Word in one call and writes the body in the next.
    Releasing on that first success made the second new_doc open an empty
    extra window. The document stays the one new_doc returns until it is
    saved, closed, or the caller passes fresh=True.

    Returns what ai_mark marked during the snippet, or None.
    """
    _TOUCHED.clear()
    return ai_mark.end()


def new_doc(host, visible=True, launch=False, fresh=False):
    """Create an empty document and mark it ours, so save_as may write it.

    launch=True starts Word, Excel or PowerPoint when the user asked for it
    and the application is not already running.

    While that document is still unsaved, a later call returns it instead of
    opening another window. This holds after a successful open too, not only
    after an error. Pass fresh=True only when the user asked for a separate
    additional document. A saved or closed document is not reused.
    """
    _TOUCHED.add(host)
    app = get_app(host, launch=launch)
    if not fresh:
        key = _UNFINISHED.get(host)
        existing = _open_by_key(app, host, key) if key else None
        if existing is not None:
            try:
                existing.Activate()
            except Exception:
                pass
            if visible:
                _show_app(app)
                _set_window_visible(existing, True)
            ai_mark.see(host, existing)
            return Pair(app, existing)
        if key:
            _UNFINISHED.pop(host, None)
    coll = collection(app, host)
    if host == "word":
        doc = coll.Add(Visible=visible)
    elif host == "ppt":
        doc = coll.Add(WithWindow=visible)
    else:
        doc = coll.Add()
        if not visible:
            _set_window_visible(doc, False)
    if visible:
        _show_app(app)
    _OWNED.add(_doc_key(doc))
    _UNFINISHED[host] = _doc_key(doc)
    ai_mark.see(host, doc)
    return Pair(app, doc)


def _unhide_before_save(doc):
    """Excel stores window visibility IN the file: a workbook saved while its
    window is hidden reopens hidden for the user next time, looking empty."""
    if doc_kind(doc) == "excel":
        _set_window_visible(doc, True)


def save_as(doc, path):
    """Write a document WE opened or created to a NEW path.

    Refused for the user's own documents: redirecting where their file saves is
    exactly the silent overwrite the guard exists to prevent. Refused when the
    target exists, too — Excel answers that with a modal "replace?" dialog,
    which over COM is a hang, not a question.
    """
    if not owned(doc):
        raise OfficeError(
            "save_as refused: this document was already open before we "
            "started",
            "SaveAs on the user's own document can silently overwrite another "
            "file. Save in place instead, or ask the user.")
    path = os.path.abspath(path)
    if os.path.exists(path) and _doc_key(doc) == path.lower():
        # Our own document, already saved at this path: saving it again in
        # place is no overwrite of anything else. A model edits a report it
        # made and then asks for the same path; refusing that sent it looking
        # through the source for a minute.
        _unhide_before_save(doc)
        doc.Save()
        return doc.FullName
    if os.path.exists(path):
        raise OfficeError(
            f"save_as refused: {path} already exists",
            "pick a new file name, or ask the user before replacing anything. "
            "To save a document again where it already is, call doc.Save().")
    _unhide_before_save(doc)
    old = _doc_key(doc)
    doc.SaveAs(path)
    _OWNED.discard(old)
    _OWNED.add(_doc_key(doc))
    return doc.FullName


def close_doc(doc, save=False):
    """Close a document WE opened or created. The user's stay open."""
    if not owned(doc):
        raise OfficeError(
            "close_doc refused: this document was already open before we "
            "started",
            "closing the user's document is their call; leave it open and say "
            "you are done with it")
    key = _doc_key(doc)
    kind = doc_kind(doc)
    if save:
        _unhide_before_save(doc)
    if kind == "ppt":
        # Presentation.Close() takes no arguments at all; saving is separate.
        if save:
            doc.Save()
        doc.Close()
    else:
        # Word: 0 = wdDoNotSaveChanges, -1 = wdSaveChanges. Excel: a bool.
        # Named, because positional COM arguments have bitten us before.
        doc.Close(SaveChanges=(-1 if save else 0))
    _OWNED.discard(key)
    out = {"closed": key, "saved": bool(save)}
    if kind in _LAUNCHED:
        # We started this app for this document: leave no empty window behind.
        # An app that holds any other document (the user's, too) stays open.
        try:
            app = get_app(kind)
            if collection(app, kind).Count == 0:
                app.Quit()
                _LAUNCHED.discard(kind)
                out["app_closed"] = True
        except Exception:
            pass
    return out


# ------------------------------------------------- discovery & verification ---
#
# These two exist because the agent WRITES THE SCRIPT. A recipe list can only
# cover what we thought of; `explore` lets the model discover the rest of the
# COM surface instead of guessing method names, and `probe` turns "did anything
# actually change?" from a judgement call into a comparison.

def explore(obj, contains=None, limit=60):
    """List the live COM object's methods and property values.

    Early binding (see _early_bind) gives real names from the type library, so
    dir() actually works on these objects. Use it when no recipe covers what
    you need:

        explore(doc, "footnote")     -> everything with 'footnote' in the name
        explore(doc.Paragraphs(1))   -> what a paragraph offers

    Returns {"methods": [...], "properties": {name: value}, "truncated": bool}.
    """
    methods, props = [], {}
    # makepy hands back a COCLASS wrapper (e.g. Document) whose dir() shows only
    # plumbing — CLSID, coclass_interfaces, default_interface. The real member
    # list lives on default_interface (_Document); attribute reads still go
    # through the wrapper, so we take names from one and values from the other.
    surface = getattr(obj, "default_interface", None) or obj
    skip = {"CLSID", "coclass_interfaces", "coclass_sources",
            "default_interface", "default_source"}
    names = [n for n in dir(surface) if not n.startswith("_") and n not in skip]
    # makepy keeps PROPERTIES in _prop_map_get_/_prop_map_put_ rather than as
    # class attributes, so dir() alone shows methods only — Document.Footnotes
    # would be invisible without this.
    for attr in ("_prop_map_get_", "_prop_map_put_"):
        names.extend(getattr(surface, attr, {}) or {})
    names = sorted(set(names))
    if contains:
        needle = contains.lower()
        names = [n for n in names if needle in n.lower()]
    hit_limit = len(names) > limit
    for name in names[:limit]:
        try:
            value = getattr(obj, name)
        except Exception as e:
            props[name] = f"<unreadable: {type(e).__name__}>"
            continue
        if callable(value):
            methods.append(name)
        elif isinstance(value, (str, int, float, bool, type(None))):
            props[name] = value if not isinstance(value, str) else value[:120]
        else:
            props[name] = f"<{type(value).__name__}>"
    return {"methods": sorted(methods), "properties": props,
            "truncated": hit_limit}


def stories(doc):
    """Every text container in a Word document, not just the body.

    Word keeps headers, footers, footnotes, endnotes, comments and text boxes
    in separate "stories". doc.Content covers the body (tables included) and
    NOTHING else, which is how a find-and-replace reports success while leaving
    the header untouched.
    """
    seen = []
    for story in doc.StoryRanges:
        current = story
        while current is not None:
            seen.append(current)
            try:
                current = current.NextStoryRange
            except Exception:
                current = None
    return seen


# Word's Find.Text is capped at 255 characters; longer patterns raise
# "The string ... is too long".
FIND_TEXT_LIMIT = 255

_WD_REVISION_DELETE = 2


def text_index(text):
    """For each character position of a Word range, its index in Range.Text.

    They differ inside tables: the end-of-cell and end-of-row mark is one
    position in the document but two characters ("\\r\\x07") in Range.Text, so
    a revision's offsets landed one character further left per cell — the
    accepted text came out garbled and replace_all reported an edit that had
    worked as incomplete. The list has one entry more than there are
    positions: the end."""
    index, i = [], 0
    while i < len(text):
        index.append(i)
        i += 2 if text[i] == "\r" and text[i + 1:i + 2] == "\x07" else 1
    index.append(len(text))
    return index


def in_mail_editor(obj) -> bool:
    """Whether obj is a Word object of Outlook's mail editor, reached through
    the Outlook guard. Such objects never get their Revisions read: a mail has
    no tracked changes, and enumerating the editor's Revisions hung Outlook
    for good (found by a step-by-step probe; every other table step ran)."""
    if type(obj).__name__ != "_Guarded":
        return False
    try:
        return bool(obj._is_word())
    except Exception:
        return False


def final_text(rng, revisions=None):
    """The story's text as it will read once all revisions are ACCEPTED.

    revisions=False reads the plain text: what a mail editor needs (see
    in_mail_editor; None decides by that).

    This is the single most important function here. With Track Changes on, a
    replacement does NOT remove the old text — Word keeps those characters and
    marks them as a deletion revision, so they are still present in
    `Range.Text`. Counting raw text therefore reports before=1, after=1,
    replaced=0 for an edit that plainly worked. Comparing against the accepted
    view is what makes verification honest under tracking.
    """
    text = rng.Text or ""
    if revisions is None:
        revisions = not in_mail_editor(rng)
    if not revisions:
        return text
    base = rng.Start
    cuts = []
    try:
        for rev in rng.Revisions:
            if rev.Type != _WD_REVISION_DELETE:
                continue
            r = rev.Range
            cuts.append((r.Start - base, r.End - base))
    except Exception:
        return text
    if not cuts:
        return text
    index = text_index(text)
    kept, pos = [], 0
    for a, b in sorted(cuts):
        a = index[max(0, min(len(index) - 1, a))]
        b = index[max(0, min(len(index) - 1, b))]
        if a > pos:
            kept.append(text[pos:a])
        pos = max(pos, b)
    kept.append(text[pos:])
    return "".join(kept)


def editable(doc):
    """The document behind what a model passes: the (app, doc) pair new_doc
    and attach return, or an Outlook draft (its editor, a Word document)."""
    return _editable(doc)[0]


def _editable(doc):
    """(document, whether it is a mail editor)."""
    if isinstance(doc, tuple) and len(doc) == 2:
        doc = doc[1]
    if in_mail_editor(doc):
        return doc, True
    if doc_kind(doc) == "unknown":
        try:
            import edit
            target = edit.resolve(doc)
            if target.kind == "mail":
                return target.doc, True
        except Exception:
            pass
    return doc, False


def doc_kind(doc):
    """'word' | 'excel' | 'ppt' for any open document object."""
    if hasattr(doc, "StoryRanges"):
        return "word"
    if hasattr(doc, "Worksheets"):
        return "excel"
    if hasattr(doc, "Slides"):
        return "ppt"
    return "unknown"


def shape_textrange(shape):
    """A shape's text object, whichever application owns it.

    PowerPoint shapes expose TextFrame.TextRange; Excel's TextFrame has
    .Characters instead and only TextFrame2 carries a TextRange. TextFrame2
    exists in all three apps, so try it first and fall back.
    """
    for getter in (lambda sh: sh.TextFrame2.TextRange,
                   lambda sh: sh.TextFrame.TextRange):
        try:
            text_range = getter(shape)
            _ = text_range.Text          # force a real COM read
            return text_range
        except Exception:
            continue
    return None


def _shape_texts(shapes, out):
    """Collect text from a Shapes collection, descending into groups/tables."""
    for i in range(1, shapes.Count + 1):
        try:
            shape = shapes(i)
        except Exception:
            continue
        try:
            if shape.Type == 6:                      # msoGroup
                _shape_texts(shape.GroupItems, out)
                continue
        except Exception:
            pass
        try:
            if shape.HasTable:
                table = shape.Table
                for r in range(1, table.Rows.Count + 1):
                    for c in range(1, table.Columns.Count + 1):
                        cell = shape_textrange(table.Cell(r, c).Shape)
                        if cell is not None:
                            out.append(cell.Text or "")
                continue
        except Exception:
            pass
        text_range = shape_textrange(shape)
        if text_range is not None:
            try:
                out.append(text_range.Text or "")
            except Exception:
                continue


def text_chunks(doc, accepted=True, revisions=None):
    """Every piece of text in the document, whatever the application.

    Word    - one chunk per story (body, headers, footers, footnotes, ...).
              `accepted` controls whether text marked deleted by Track Changes
              is excluded; see final_text().
    Excel   - used-range cell values plus shape text, per worksheet.
    PPT     - shape text, table cells and speaker notes, per slide.

    Only Word has revision tracking, so `accepted` is a no-op elsewhere.
    """
    kind = doc_kind(doc)
    chunks = []
    if kind == "word":
        for story in stories(doc):
            try:
                chunks.append(final_text(story, revisions) if accepted else (story.Text or ""))
            except Exception:
                continue
        return chunks
    if kind == "excel":
        for ws in doc.Worksheets:
            try:
                values = ws.UsedRange.Value
            except Exception:
                values = None
            if isinstance(values, tuple):
                for row in values:
                    cells = row if isinstance(row, tuple) else (row,)
                    for cell in cells:
                        if cell is not None:
                            chunks.append(str(cell))
            elif values is not None:
                chunks.append(str(values))
            try:
                _shape_texts(ws.Shapes, chunks)
            except Exception:
                pass
        return chunks
    if kind == "ppt":
        for slide in doc.Slides:
            try:
                _shape_texts(slide.Shapes, chunks)
            except Exception:
                pass
            try:
                _shape_texts(slide.NotesPage.Shapes, chunks)
            except Exception:
                pass
        return chunks
    return chunks


def count_text(doc, needle, match_case=True, accepted=True, revisions=None):
    """Occurrences of `needle` anywhere in the document, in any application.

    accepted=True  -> count the text as it will read once Word revisions are
                      accepted (what the reader actually sees).
    accepted=False -> count raw characters, including Word's tracked deletions.
    """
    total = 0
    for text in text_chunks(doc, accepted=accepted, revisions=revisions):
        total += (text.count(needle) if match_case
                  else text.lower().count(needle.lower()))
    return total


def _replace_long(doc, story, old, new, match_case):
    """Replace a pattern longer than Find.Text accepts (255 characters).

    Find locates the first 255 characters; the range is then stretched to the
    full length and compared, and only an exact match is replaced. Setting
    Range.Text honours Track Changes, like Find's own replace. The search
    resumes after each replacement. With tracking on, the old text stays in
    the story as a deletion next to the new one, and Find still matches it,
    so the search skips both; otherwise it would replace the same spot again
    and again.
    """
    head = old[:FIND_TEXT_LIMIT]
    wanted = old if match_case else old.lower()
    tracked = bool(getattr(doc, "TrackRevisions", False))
    position = story.Start
    for _ in range(2_000):                       # a hard stop against a runaway loop
        rng = story.Duplicate
        rng.SetRange(position, story.End)
        find = rng.Find
        find.ClearFormatting()
        find.Text = head
        find.Forward = True
        find.Wrap = 0                            # wdFindStop
        find.MatchCase = match_case
        find.MatchWildcards = False
        if not find.Execute():
            return
        start = rng.Start
        candidate = story.Duplicate
        candidate.SetRange(start, start + len(old))
        text = candidate.Text or ""
        if (text if match_case else text.lower()) == wanted:
            candidate.Text = new
            position = start + len(old) + len(new) if tracked else candidate.End
        else:
            position = start + 1


def _replace_word(doc, old, new, match_case):
    long_pattern = len(old) > FIND_TEXT_LIMIT
    for story in stories(doc):
        try:
            if long_pattern:
                _replace_long(doc, story, old, new, match_case)
                continue
            find = story.Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Text = old
            find.Replacement.Text = new
            find.Forward = True
            find.Wrap = 0                # wdFindStop: stay inside this story
            find.MatchCase = match_case
            find.MatchWildcards = False
            find.Execute(Replace=2)      # 2 = wdReplaceAll; NAME the argument
        except Exception:
            continue                     # protected or empty story
    return long_pattern


def _replace_excel(doc, old, new, match_case):
    """Cells via Excel's own Replace, plus shape text by hand."""
    for ws in doc.Worksheets:
        try:
            ws.Cells.Replace(What=old, Replacement=new, LookAt=2,
                             MatchCase=match_case)      # 2 = xlPart
        except Exception:
            pass
        try:
            _replace_shapes(ws.Shapes, old, new, match_case)
        except Exception:
            pass
    return False


def _replace_shapes(shapes, old, new, match_case):
    for i in range(1, shapes.Count + 1):
        try:
            shape = shapes(i)
        except Exception:
            continue
        try:
            if shape.Type == 6:                        # msoGroup
                _replace_shapes(shape.GroupItems, old, new, match_case)
                continue
        except Exception:
            pass
        try:
            if shape.HasTable:
                table = shape.Table
                for r in range(1, table.Rows.Count + 1):
                    for c in range(1, table.Columns.Count + 1):
                        cell = shape_textrange(table.Cell(r, c).Shape)
                        if cell is not None:
                            _replace_textrange(cell, old, new, match_case)
                continue
        except Exception:
            pass
        text_range = shape_textrange(shape)
        if text_range is not None:
            _replace_textrange(text_range, old, new, match_case)


def _replace_textrange(text_range, old, new, match_case):
    """Replace inside one shape's text.

    PowerPoint's Replace() handles a SINGLE hit and returns it, so it has to be
    looped (capped, in case the replacement contains the search text). Excel's
    TextRange2 has no usable Replace, so fall back to rewriting the whole
    string — shape text is short, and this keeps one code path for every app.
    """
    try:
        for _ in range(500):
            found = text_range.Replace(FindWhat=old, ReplaceWhat=new,
                                       MatchCase=match_case, WholeWords=False)
            if found is None:
                return
        return
    except Exception:
        pass
    try:
        text = text_range.Text or ""
    except Exception:
        return
    if match_case:
        if old in text:
            text_range.Text = text.replace(old, new)
        return
    lowered, needle = text.lower(), old.lower()
    if needle not in lowered:
        return
    rebuilt, at = [], 0
    while True:
        hit = lowered.find(needle, at)
        if hit == -1:
            rebuilt.append(text[at:])
            break
        rebuilt.append(text[at:hit])
        rebuilt.append(new)
        at = hit + len(old)
    text_range.Text = "".join(rebuilt)


def _replace_ppt(doc, old, new, match_case):
    for slide in doc.Slides:
        try:
            _replace_shapes(slide.Shapes, old, new, match_case)
        except Exception:
            pass
        try:
            _replace_shapes(slide.NotesPage.Shapes, old, new, match_case)
        except Exception:
            pass
    return False


def replace_all(doc, pairs, match_case=True):
    """Replace every (old, new) pair everywhere in the document, then prove it.

    Works on Word, Excel and PowerPoint:

        Word   - every story: body, tables, headers, footers, footnotes,
                 endnotes, comments, text boxes. With Track Changes on, each
                 hit lands as its own reviewable revision.
        Excel  - every worksheet's cells, plus shape and table text.
        PPT    - every slide's shapes, tables and speaker notes.

    Each row reports, separately:

        visible_before / visible_after  occurrences in the ACCEPTED text
        replaced                        how many actually changed
        in_revisions                    old copies kept as Word tracked
                                        deletions (always 0 outside Word)
        inserted                        occurrences of the new text
        complete                        nothing left visible

    `complete` is never True while the old text is still visible, which is the
    guarantee raw before/after counting could not give under Track Changes.
    """
    doc, mail = _editable(doc)
    revisions = False if mail else None          # a mail editor: never its Revisions
    kind = doc_kind(doc)
    if kind == "unknown":
        raise OfficeError("replace_all does not know this document type",
                          "expected a Word document, Excel workbook or "
                          "PowerPoint presentation")
    rows = []
    for old, new in pairs:
        new = fix_text(new)
        visible_before = count_text(doc, old, match_case, accepted=True, revisions=revisions)
        if kind == "word":
            long_pattern = _replace_word(doc, old, new, match_case)
        elif kind == "excel":
            long_pattern = _replace_excel(doc, old, new, match_case)
        else:
            long_pattern = _replace_ppt(doc, old, new, match_case)
        visible_after = count_text(doc, old, match_case, accepted=True, revisions=revisions)
        raw_after = count_text(doc, old, match_case, accepted=False)
        rows.append({
            "host": kind,
            "old": old,
            "new": new,
            "visible_before": visible_before,
            "visible_after": visible_after,
            "replaced": visible_before - visible_after,
            "in_revisions": max(0, raw_after - visible_after),
            "inserted": count_text(doc, new, match_case, accepted=True, revisions=revisions),
            "found": visible_before > 0,
            "long_pattern": long_pattern,
            "complete": visible_after == 0,
        })
        if mail:
            rows[-1]["host"] = "mail"
    return rows


def probe(doc):
    """Fingerprint a document so you can prove an edit landed.

        before = probe(doc)
        ...make the edit...
        after = probe(doc)
        print(before, after)      # if they are equal, NOTHING happened

    Catches the silent no-op class of bug (a COM call returning True while
    changing nothing) without you having to eyeball the whole document.
    Auto-detects Word / Excel / PowerPoint.
    """
    import hashlib

    def digest(text):
        return hashlib.sha1(text.encode("utf-8", "replace")).hexdigest()[:12]

    if hasattr(doc, "Paragraphs") and hasattr(doc, "Revisions"):
        body = doc.Content.Text
        # Hash EVERY story: a header or footnote edit leaves the body hash
        # unchanged, which made probe() blind to exactly the edits that are
        # hardest to eyeball.
        parts = []
        for story in stories(doc):
            try:
                parts.append(final_text(story))
            except Exception:
                pass
        joined = chr(31).join(parts)
        return {"host": "word", "name": doc.Name,
                "paragraphs": doc.Paragraphs.Count,
                "revisions": 0 if in_mail_editor(doc) else doc.Revisions.Count,
                "chars": len(body),
                "stories": len(parts), "sha": digest(joined),
                "body_sha": digest(body), "tail": body[-80:]}
    if hasattr(doc, "Worksheets"):
        parts, cells = [], 0
        for ws in doc.Worksheets:
            try:
                used = ws.UsedRange
                parts.append(f"{ws.Name}:{used.Address}")
                cells += used.Count
            except Exception:
                parts.append(f"{ws.Name}:?")
        values = []
        try:
            for ws in doc.Worksheets:
                values.append(str(ws.UsedRange.Value))
        except Exception:
            pass
        return {"host": "excel", "name": doc.Name, "sheets": len(parts),
                "used": parts, "cells": cells, "sha": digest("".join(values))}
    if hasattr(doc, "Slides"):
        titles = []
        for sl in doc.Slides:
            try:
                titles.append(sl.Shapes.Title.TextFrame.TextRange.Text
                              if sl.Shapes.HasTitle else "")
            except Exception:
                titles.append("?")
        return {"host": "ppt", "name": doc.Name, "slides": doc.Slides.Count,
                "titles": titles, "sha": digest("|".join(titles))}
    return {"host": "unknown", "repr": repr(doc)[:120]}


# ----------------------------------------------------------------- status ---

def recovery_warning(name, path):
    """Detect an AutoRecovery / autosaved copy masquerading as the real file.

    After a crash, sleep, or a lost network share, Office reopens documents as
    recovery copies: a workbook becomes "<name> (version 1).xlsb" under the
    per-user Microsoft/Excel folder, and PowerPoint's FullName stops being a
    path at all. They look normal in the UI, so an agent will happily edit the
    copy and report success while the user's real file stays untouched.
    Observed on this machine after an overnight sleep.
    """
    low_name, low_path = (name or "").lower(), (path or "").lower()
    markers = ("autorecovery", "autorecovered", "automatikusan",
               "(version 1)", "[recovered]", "helyreall")
    if any(m in low_name or m in low_path for m in markers):
        return "this is an Office AutoRecovery copy, NOT the user's file"
    for folder in ("/microsoft/excel", "/microsoft/word", "/microsoft/powerpoint",
                   "/temp/", "/appdata/"):
        if folder in low_path.replace("\\", "/"):
            return ("the file sits in an Office recovery/temp folder, "
                    "not its real location")
    # A document that was never saved is NOT a recovery copy. PowerPoint
    # reports a new deck's FullName as its bare title ("Bemutato1"), which
    # used to land here and get flagged `do_not_edit_until_confirmed` -- so
    # the agent refused to touch the presentation the user was looking at and
    # asked them to save it first. There is no "real file" being missed in
    # that case: the live COM object IS what is on screen. The genuine
    # recovery cases are the ones above, which match on name and folder.
    return None


def status():
    """What is running and what is open, as a dict.

    Named `status` because that is what the skill document calls it and what
    anyone reaching for it will type. It used to exist only as the CLI
    subcommand handler `cmd_status`, so `from office import status` raised an
    ImportError on a document that promised otherwise.

    Returns, per host: whether it is running, and for each open document its
    name, path, saved state, whether the file can be backed up at all, and for
    Word whether revision tracking is on and how many revisions exist. A
    document that looks like a crash-recovery copy carries a WARNING.
    """
    w = _win32()
    report = {}
    # Touch COM once so EARLY_BINDING is populated before we report it.
    for host in HOSTS:
        try:
            get_app(host)
            break
        except Exception:
            continue
    report["com"] = binding_status()
    for host, (prog, coll_name) in HOSTS.items():
        entry = {"running": False, "documents": []}
        try:
            app = w.GetActiveObject(prog)
        except Exception:
            report[host] = entry
            continue
        entry["running"] = True
        try:
            for d in getattr(app, coll_name):
                item = {
                    "name": d.Name,
                    "path": getattr(d, "FullName", ""),
                    "saved": bool(d.Saved),
                }
                if host == "word":
                    # Word refuses these while a comment card is selected in
                    # its pane; that cost the whole Word list its documents.
                    try:
                        item["track_revisions"] = bool(d.TrackRevisions)
                        item["revisions"] = d.Revisions.Count
                    except Exception as e:
                        item["revisions_error"] = str(e)[:160]
                # Say up front whether the safety protocol's backup step is
                # even possible: a SharePoint/OneDrive document has no local
                # file to copy, so version history is the only net.
                if item["path"].lower().startswith("http"):
                    item["storage"] = "sharepoint"
                    item["backup_possible"] = False
                    item["backup_note"] = ("no local copy exists; SharePoint "
                                           "version history is the only undo")
                elif ":" not in item["path"][:3]:
                    # Never saved: the title is all there is. Editing is fine
                    # -- it is the document on screen -- there is just no file
                    # to copy first.
                    item["storage"] = "unsaved"
                    item["backup_possible"] = False
                    item["backup_note"] = ("never saved, so there is no file to "
                                           "back up; edits apply to the open document")
                else:
                    item["storage"] = "local"
                    item["backup_possible"] = True
                warning = recovery_warning(item["name"], item["path"])
                if warning:
                    item["WARNING"] = warning
                    item["do_not_edit_until_confirmed"] = True
                entry["documents"].append(item)
        except Exception as e:
            entry["error"] = str(e)
        report[host] = entry
    try:
        import outlook
        report["outlook"] = outlook.outlook_status()
    except Exception as e:
        report["outlook"] = {"running": False, "note": str(e)}
    report["ai_marking"] = ai_mark.describe()
    return report


def cmd_status(a):
    out(status())


# ------------------------------------------------------------------ word ---

def cmd_word_structure(a):
    doc = pick(get_app("word"), "word", a.name)
    headings = []
    for i, p in enumerate(doc.Paragraphs, 1):
        style = ""
        try:
            style = str(p.Style.NameLocal)
        except Exception:
            pass
        if "eading" in style or "ímsor" in style or "Címsor" in style:
            headings.append({
                "paragraph": i,
                "style": style,
                "text": p.Range.Text.strip(),
            })
    out({
        "name": doc.Name,
        "paragraphs": doc.Paragraphs.Count,
        "words": doc.Words.Count,
        "tables": doc.Tables.Count,
        "track_revisions": bool(doc.TrackRevisions),
        "revisions": doc.Revisions.Count,
        "saved": bool(doc.Saved),
        "headings": headings,
    })


def cmd_word_text(a):
    doc = pick(get_app("word"), "word", a.name)
    text = doc.Content.Text
    chunk = text[a.offset:a.offset + a.max_chars]
    out({
        "name": doc.Name,
        "offset": a.offset,
        "returned_chars": len(chunk),
        "total_chars": len(text),
        "truncated": a.offset + len(chunk) < len(text),
        "text": chunk,
    })


def cmd_word_selection(a):
    app = get_app("word")
    sel = app.Selection
    out({
        "text": sel.Text,
        "start": sel.Start,
        "end": sel.End,
        "paragraph_index": sel.Range.Paragraphs(1).Range.Start,
        "document": app.ActiveDocument.Name,
    })


def cmd_word_track(a):
    doc = pick(get_app("word"), "word", a.name)
    if a.state in ("on", "off"):
        doc.TrackRevisions = (a.state == "on")
    out({
        "name": doc.Name,
        "track_revisions": bool(doc.TrackRevisions),
        "revisions": doc.Revisions.Count,
    })


def cmd_word_revisions(a):
    doc = pick(get_app("word"), "word", a.name)
    kinds = {1: "insert", 2: "delete", 3: "property"}
    revs = []
    for i, r in enumerate(doc.Revisions, 1):
        try:
            text = r.Range.Text
        except Exception:
            text = None
        revs.append({
            "index": i,
            "type": kinds.get(r.Type, r.Type),
            "author": r.Author,
            "text": text,
        })
    out({"name": doc.Name, "count": len(revs), "revisions": revs})


# ----------------------------------------------------------------- excel ---

def cmd_excel_sheets(a):
    wb = pick(get_app("excel"), "excel", a.name)
    sheets = []
    for ws in wb.Worksheets:
        try:
            used = str(ws.UsedRange.Address)
        except Exception:
            used = ""
        sheets.append({
            "name": ws.Name,
            "used_range": used,
            "visible": ws.Visible == -1,
        })
    out({"name": wb.Name, "path": wb.FullName, "saved": bool(wb.Saved),
         "sheets": sheets})


def _resolve_range(wb, reference):
    """'Sheet1!A1:D5' or 'Sheet1!used' or plain 'A1:D5' on the active sheet."""
    if "!" in reference:
        sheet_name, addr = reference.split("!", 1)
        ws = wb.Worksheets(sheet_name)
    else:
        ws, addr = wb.ActiveSheet, reference
    if addr.lower() == "used":
        return ws, ws.UsedRange
    return ws, ws.Range(addr)


def cmd_excel_read(a):
    wb = pick(get_app("excel"), "excel", a.name)
    ws, rng = _resolve_range(wb, a.range)
    values = rng.Formula if a.formulas else rng.Value
    if not isinstance(values, tuple):
        values = ((values,),)
    grid = [[c for c in row] if isinstance(row, tuple) else [row]
            for row in values]
    out({
        "workbook": wb.Name,
        "sheet": ws.Name,
        "address": str(rng.Address),
        "formulas": bool(a.formulas),
        "values": grid,
    })


def cmd_excel_write(a):
    wb = pick(get_app("excel"), "excel", a.name)
    ws, rng = _resolve_range(wb, a.range)
    try:
        values = json.loads(a.values)
    except json.JSONDecodeError as e:
        fail(f"--values is not valid JSON: {e}",
             'It must be a 2D array, even for one cell: [["x"]]')
    if not isinstance(values, list) or not values or \
            not all(isinstance(r, list) for r in values):
        fail("--values must be a 2D JSON array",
             'One cell is [["x"]], one row is [["a","b"]].')
    # Excel turns a text starting with "=" into a formula on --values too.
    risky = [v for row in values for v in row if network_formula(v)]
    if risky:
        fail(f"refused: {risky[0][:60]!r} is a formula that reaches the network "
             "or another program", "write it as text, or ask the user to enter it")

    previous = rng.Value
    if not isinstance(previous, tuple):
        previous = ((previous,),)
    prev_grid = [[c for c in row] if isinstance(row, tuple) else [row]
                 for row in previous]

    target = ws.Range(
        rng.Cells(1, 1),
        rng.Cells(len(values), max(len(r) for r in values)),
    )
    if a.formulas:
        target.Formula = values
    else:
        target.Value = values

    out({
        "workbook": wb.Name,
        "sheet": ws.Name,
        "address": str(target.Address),
        "written_rows": len(values),
        "previous_values": prev_grid,
    })


# ------------------------------------------------------------ powerpoint ---

def cmd_ppt_outline(a):
    pres = pick(get_app("ppt"), "ppt", a.name)
    slides = []
    for s in pres.Slides:
        shapes = []
        for sh in s.Shapes:
            try:
                if sh.HasTextFrame and sh.TextFrame.HasText:
                    shapes.append({
                        "name": sh.Name,
                        "text": sh.TextFrame.TextRange.Text,
                    })
            except Exception:
                pass
        notes = ""
        try:
            notes = s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
        except Exception:
            pass
        slides.append({"index": s.SlideIndex, "shapes": shapes,
                       "notes": notes})
    out({"name": pres.Name, "path": pres.FullName, "saved": bool(pres.Saved),
         "slide_count": pres.Slides.Count, "slides": slides})


# ---------------------------------------------------------------- backup ---

def backup(doc):
    """Copy the document's file next to itself as name.bak-<timestamp>.ext.

    A library function so the safety protocol's first write step works inside
    office_exec. It used to exist only as the CLI command, which sent agents
    out to the terminal for the backup and they then stayed there for the edit
    too.

    The copy is of the file as last saved. The document is NOT saved first:
    that would overwrite the user's file with whatever is in the window, which
    is the very thing a backup is meant to protect. Unsaved changes stay in the
    open document, and the answer says when there are any. The backup gets a
    name of its own, created exclusively, so a second backup in the same
    second never replaces the first.
    """
    path = doc.FullName
    # Order matters: a SharePoint URL is neither absolute nor local, so it has
    # to be recognised before the "never saved" check claims it.
    if path.lower().startswith("http"):
        raise OfficeError(
            "the document lives on SharePoint/OneDrive, not a local path",
            f"FullName is {path!r}. A file copy is not possible; rely on "
            "version history there, or ask the user to save a local copy.")
    if not path or not os.path.splitext(path)[1] or not os.path.isabs(path)             or not os.path.isfile(path):
        raise OfficeError(
            "this document has never been saved to disk",
            "There is no file to copy. Make the edit and say it is still "
            "unsaved.")
    stamp = _dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    root, ext = os.path.splitext(path)
    for n in range(1, 1000):
        dest = f"{root}.bak-{stamp}{'' if n == 1 else f'-{n}'}{ext}"
        try:
            fd = os.open(dest, os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_BINARY", 0))
        except FileExistsError:
            continue
        with os.fdopen(fd, "wb") as target, open(path, "rb") as source:
            shutil.copyfileobj(source, target)
        shutil.copystat(path, dest)
        break
    else:
        raise OfficeError("no free backup name", f"too many backups of {path} in one second")
    result = {"document": doc.Name, "source": path, "backup": dest}
    try:
        unsaved = not doc.Saved
    except Exception:
        unsaved = False
    if unsaved:
        result["unsaved_changes_not_in_backup"] = True
        result["note"] = ("the backup is the file as last saved; the document has "
                          "unsaved changes, which stay in the open window")
    return result


def cmd_backup(a):
    out(backup(pick(get_app(a.host), a.host, a.name)))


# ------------------------------------------------------------------ exec ---

def cmd_exec(a):
    if bool(a.code) == bool(a.code_file):
        fail("give exactly one of --code or --code-file")
    if a.code_file:
        with open(a.code_file, "r", encoding="utf-8") as fh:
            source = fh.read()
    else:
        source = a.code

    if a.warm:
        # Warm path: the daemon owns the namespace, so `attach` is preloaded
        # and any variable defined here survives into the next call.
        resp = daemon_request({"op": "exec", "code": source})
        emit(resp, 0 if resp.get("ok") else 1)

    refusal = refuse(source)
    if refusal:
        emit(refusal, 1)

    app = get_app(a.host, launch=a.launch)
    doc = None
    try:
        doc = pick(app, a.host, a.name) if collection(app, a.host).Count else None
    except SystemExit:
        raise
    except Exception:
        doc = None

    scope = {"app": app, "doc": doc, "json": json, "os": os}
    try:
        try:
            value = eval(compile(source, "<code>", "eval"), scope)
        except SyntaxError:
            exec(compile(source, "<code>", "exec"), scope)
            value = scope.get("result")
    except Exception as e:
        code = getattr(e, "hresult", None) or (e.args[0] if e.args else None)
        if code == _CALL_REJECTED:
            fail(f"Office rejected the call: {e}",
                 "Usually a modal dialog is open in the application. Ask the "
                 "user to dismiss it. Do not retry blindly.")
        fail(f"{type(e).__name__}: {e}")

    try:
        json.dumps(value)
    except TypeError:
        value = str(value)
    out({"host": a.host, "document": doc.Name if doc else None,
         "result": value})


# ------------------------------------------------- warm daemon (optional) ---
#
# Cold `exec` pays ~250 ms of interpreter + COM attach per call and keeps no
# state. For long multi-step sessions — or for agents that can only shell out —
# `exec --warm` talks to a background daemon that holds the COM objects and a
# persistent namespace, so variables survive between calls like a notebook.
# The daemon exits by itself after 45 idle minutes.
#
# Transport: 127.0.0.1 TCP on a random port + a per-user token, both written to
# %LOCALAPPDATA%\office-live\daemon.json. Newline-delimited JSON frames.

RUNTIME_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                           "office-live")
INFO_PATH = os.path.join(RUNTIME_DIR, "daemon.json")
IDLE_EXIT_SECONDS = 45 * 60

# ----------------------------------------------------------------- guard ---
#
# refuse() reads a snippet before it runs and turns away the calls that destroy
# the human review trail, send something, or reach the user's files and
# mailbox past the helpers. It is a GUARD RAIL AGAINST ACCIDENTAL MISTAKES, NOT
# A SECURITY BOUNDARY: the snippet is ordinary Python with the full COM object
# model in reach, and code written to get around a static check will get
# around it. What it does do is make the natural thing to type also the safe
# thing, and refuse the obvious spellings of a bypass (getattr with a built
# name, a space before the parenthesis, a lowercase ProgID, the wrappers'
# private attributes).
#
# The check reads the syntax tree, not the text, so a mail body that mentions
# "SaveAs" is not refused and `m.Send ()` is. COM names are matched without
# regard to case, as COM itself does under dynamic dispatch.

_GUARD_HINT = ("the reason names the safe route; review decisions, sending and "
               "file lifecycle stay with the user. This check is a guard rail "
               "against mistakes, not a security boundary: do not look for a "
               "way around it.")

_WHY_ACCEPT = "accepting revisions erases the review trail - that is the human reviewer's call"
_WHY_REJECT = "rejecting revisions erases the review trail - that is the human reviewer's call"
_WHY_SAVEAS = ("raw SaveAs can silently overwrite another file - use save_as(doc, path), "
               "which allows it for documents this session opened or created")
_WHY_CLOSE = ("raw Close would also close the user's documents - use close_doc(doc), "
              "which allows it for documents this session opened or created "
              "(for a Python file, use `with open(...)`)")
_WHY_QUIT = "quitting the application is the user's call"
_WHY_SEND = ("sending is the user's call - compose the item, call .Display(), and "
             "let them review it and press Send")
_WHY_RAW = ("reach Outlook through attach('outlook') or the outlook helpers - a raw "
            "Outlook object skips the send/save guard")
_WHY_PRIVATE = ("private attributes (a leading underscore) reach past the helpers and "
                "their guard - use the public helpers and COM properties")
_WHY_DYNAMIC = ("an attribute name built at run time cannot be checked - write it "
                "literally (m.Subject), or loop over a literal list: "
                "for name in ('Subject', 'To'): getattr(m, name)")
_WHY_EVAL = "code built at run time cannot be checked - write the code itself"
_WHY_TRACK = "never turn revision tracking off (only `doc.TrackRevisions = True` is allowed)"
_WHY_ALERTS = "suppressing Office alerts hides destructive prompts"
_WHY_FORMULA = ("a formula that reaches the network or another program (WEBSERVICE, "
                "IMAGE, RTD, CALL, REGISTER.ID, a DDE link like =cmd|...) is not "
                "written from here - HYPERLINK is fine; ask the user to enter it "
                "themselves if they really want it")

# COM member names (lowercase) refused wherever they are touched, called or not:
# `f = m.Send; f()` is the same call as `m.Send()`.
_REFUSED_MEMBERS = {
    "acceptall": _WHY_ACCEPT, "acceptallrevisions": _WHY_ACCEPT,
    "acceptallrevisionsshown": _WHY_ACCEPT,
    "rejectall": _WHY_REJECT, "rejectallrevisions": _WHY_REJECT,
    "rejectallrevisionsshown": _WHY_REJECT,
    "saveas": _WHY_SAVEAS, "saveas2": _WHY_SAVEAS, "saveas3": _WHY_SAVEAS,
    "close": _WHY_CLOSE, "quit": _WHY_QUIT,
    "send": _WHY_SEND, "sendmail": _WHY_SEND, "sendforreview": _WHY_SEND,
    "sendfax": _WHY_SEND,
}
# Refused only when called: `.Accept()` / `.Reject()` on a revision.
_REFUSED_CALLS = {"accept": _WHY_ACCEPT, "reject": _WHY_REJECT}
# Dunder names harmless to read; every other leading-underscore attribute is
# refused (pywin32's _oleobj_ / _ApplyTypes_, the guard's _o, _unwrap, ...).
_HARMLESS_DUNDERS = {"__name__", "__qualname__", "__doc__", "__module__", "__class__",
                     "__len__", "__iter__", "__next__", "__enter__", "__exit__"}
# Calls that run text as code, or fetch an attribute by a name the check
# cannot see.
_REFUSED_BUILTINS = {"eval": _WHY_EVAL, "exec": _WHY_EVAL, "compile": _WHY_EVAL,
                     "__import__": _WHY_EVAL, "attrgetter": _WHY_DYNAMIC,
                     "methodcaller": _WHY_DYNAMIC}

# Outlook's ProgID and CLSID, in any case: a raw Outlook object skips _Guarded.
_OUTLOOK_ID = None
# Formula functions that reach the network or another program. FILTERXML on
# its own only parses text; with WEBSERVICE inside it is caught by WEBSERVICE.
_NETWORK_FORMULA = None


def _guard_patterns():
    global _OUTLOOK_ID, _NETWORK_FORMULA
    import re
    if _OUTLOOK_ID is None:
        _OUTLOOK_ID = re.compile(
            r"outlook\.application|0006f03a-0000-0000-c000-000000000046", re.I)
        _NETWORK_FORMULA = re.compile(
            r"\b(webservice|image|rtd|call|register\.id|sql\.request)\("
            r"|^[=+\-@]'?[A-Za-z0-9_.]+'?\|", re.I)
    return _OUTLOOK_ID, _NETWORK_FORMULA


def network_formula(value):
    """True when `value` is an Excel formula that would reach the network or
    another program: WEBSERVICE (also inside FILTERXML), IMAGE, RTD, CALL,
    REGISTER.ID, SQL.REQUEST, or a DDE link (=cmd|' /c ...'!A0). HYPERLINK
    only makes a link the user clicks, and is allowed."""
    if not isinstance(value, str):
        return False
    text = value.lstrip()
    if text[:1] not in ("=", "+", "-", "@"):
        return False
    return bool(_guard_patterns()[1].search(text))


def _fold_str(node):
    """The string a constant expression builds ('Se' + 'nd', f"=WEB{''}SERVICE"),
    or None. Placeholders of an f-string count as empty text."""
    import ast
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    if isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        left, right = _fold_str(node.left), _fold_str(node.right)
        if left is not None and right is not None:
            return left + right
        return None
    if isinstance(node, ast.JoinedStr):
        return "".join(v.value if isinstance(v, ast.Constant) and isinstance(v.value, str)
                       else "" for v in node.values)
    if (isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
            and node.func.attr in ("join", "format", "lower", "upper", "capitalize",
                                   "title", "strip", "replace")):
        # "".join(["Se", "nd"]), "SEND".lower(): fold what is literal.
        base = _fold_str(node.func.value)
        if base is None:
            return None
        if node.func.attr == "join" and node.args and isinstance(node.args[0], (ast.List, ast.Tuple)):
            parts = [_fold_str(e) for e in node.args[0].elts]
            return None if None in parts else base.join(parts)
        if node.func.attr in ("lower", "upper", "capitalize", "title", "strip") and not node.args:
            return getattr(base, node.func.attr)()
        return None
    return None


def _literal_names(tree):
    """Variable -> the strings it can hold, for the plain cases: `n = "Subject"`
    and `for n in ("Subject", "To")`. Anything else is unknown."""
    import ast
    known = {}
    for node in ast.walk(tree):
        if isinstance(node, (ast.For, ast.comprehension)) and isinstance(node.target, ast.Name):
            if isinstance(node.iter, (ast.List, ast.Tuple, ast.Set)):
                values = [_fold_str(e) for e in node.iter.elts]
                if None not in values:
                    known.setdefault(node.target.id, set()).update(values)
                    continue
            known[node.target.id] = None
        elif isinstance(node, ast.Assign):
            value = _fold_str(node.value)
            for target in node.targets:
                if isinstance(target, ast.Name):
                    if value is None or known.get(target.id, set()) is None:
                        known[target.id] = None
                    else:
                        known.setdefault(target.id, set()).add(value)
    return known


def _member_refusal(name, called=False):
    low = name.lower()
    if low in _REFUSED_MEMBERS:
        return _REFUSED_MEMBERS[low]
    if called and low in _REFUSED_CALLS:
        return _REFUSED_CALLS[low]
    if low.startswith("_") and low not in _HARMLESS_DUNDERS:
        return _WHY_PRIVATE
    return None


def _setter_refusal(name, value_node):
    """Assigning `name` = value: TrackRevisions only to a literal true value,
    DisplayAlerts never."""
    import ast
    low = name.lower()
    if low == "displayalerts":
        return _WHY_ALERTS
    if low == "trackrevisions":
        if isinstance(value_node, ast.Constant) and value_node.value in (True, 1, -1) \
                and value_node.value is not False:
            return None
        return _WHY_TRACK
    return None


def _assign_refusals(target, value):
    import ast
    if isinstance(target, ast.Attribute):
        why = _setter_refusal(target.attr, value)
        if why:
            yield why
    elif isinstance(target, (ast.Tuple, ast.List)):
        values = (value.elts if isinstance(value, (ast.Tuple, ast.List))
                  and len(value.elts) == len(target.elts) else [None] * len(target.elts))
        for sub, sub_value in zip(target.elts, values):
            yield from _assign_refusals(sub, sub_value)


def _ast_refusal(tree):
    """The first reason to refuse the parsed snippet, or None."""
    import ast
    outlook_id, _ = _guard_patterns()
    names = None
    called = {id(n.func) for n in ast.walk(tree) if isinstance(n, ast.Call)}
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute):
            why = _member_refusal(node.attr, called=id(node) in called)
            if why:
                return why
            if node.attr in ("attrgetter", "methodcaller"):
                return _WHY_DYNAMIC
        elif isinstance(node, ast.Name):
            if node.id in _REFUSED_BUILTINS and id(node) in called:
                return _REFUSED_BUILTINS[node.id]
            if node.id.startswith(("_unwrap", "_raw_", "_Guarded", "_Composed")):
                return _WHY_PRIVATE
        elif isinstance(node, (ast.Import, ast.ImportFrom)):
            for alias in node.names:
                if alias.name.split(".")[-1].startswith("_") and alias.name != "__future__":
                    return _WHY_PRIVATE
                if alias.name.split(".")[-1] in ("attrgetter", "methodcaller"):
                    return _WHY_DYNAMIC
        elif isinstance(node, ast.Assign):
            for target in node.targets:
                for why in _assign_refusals(target, node.value):
                    return why
        elif isinstance(node, (ast.AugAssign, ast.AnnAssign)):
            if isinstance(node.target, ast.Attribute):
                why = _setter_refusal(node.target.attr,
                                      None if isinstance(node, ast.AugAssign) else node.value)
                if why:
                    return why
        elif isinstance(node, ast.Delete):
            for target in node.targets:
                if isinstance(target, ast.Attribute) and target.attr.lower() in (
                        "trackrevisions", "displayalerts"):
                    return _WHY_TRACK
        elif isinstance(node, ast.Call):
            func = node.func
            fname = (func.id if isinstance(func, ast.Name)
                     else func.attr if isinstance(func, ast.Attribute) else "")
            if fname in ("getattr", "setattr", "delattr", "hasattr") and len(node.args) >= 2:
                attr = _fold_str(node.args[1])
                if attr is not None:
                    candidates = {attr}
                elif isinstance(node.args[1], ast.Name):
                    if names is None:
                        names = _literal_names(tree)
                    candidates = names.get(node.args[1].id)
                else:
                    candidates = None
                if candidates is None:
                    if fname == "hasattr":
                        continue
                    return _WHY_DYNAMIC
                for attr in candidates:
                    why = _member_refusal(attr, called=True)
                    if why and fname != "hasattr":
                        return why
                    if fname == "setattr" and len(node.args) >= 3:
                        why = _setter_refusal(attr, node.args[2])
                        if why:
                            return why
                    if fname == "delattr" and attr.lower() in ("trackrevisions", "displayalerts"):
                        return _WHY_TRACK
            if fname == "get_app" and node.args:
                host = _fold_str(node.args[0])
                if host is None or host.lower() == "outlook":
                    return _WHY_RAW
        if isinstance(node, (ast.Constant, ast.BinOp, ast.JoinedStr, ast.Call)):
            text = _fold_str(node)
            if text:
                if outlook_id.search(text):
                    return _WHY_RAW
                if network_formula(text):
                    return _WHY_FORMULA
    return None


def refuse(code):
    """A refusal dict if `code` would make a refused call, else None.

    A guard rail against accidental mistakes, not a security boundary: see the
    note above _GUARD_HINT."""
    import ast
    try:
        tree = ast.parse(code or "", mode="exec")
    except (SyntaxError, ValueError):
        # It cannot run as it is. The kernel and the daemon check again after
        # snippet_fix has repaired it, right before it runs.
        return None
    why = _ast_refusal(tree)
    if why is None:
        return None
    return {"ok": False, "error": f"refused: {why}", "hint": _GUARD_HINT}


def run_snippet(code, ns):
    """Exec `code` in `ns`, notebook-style: statements run, and if the last
    node is an expression its value becomes the result."""
    import ast
    import contextlib
    import io

    stdout = io.StringIO()
    tree = ast.parse(code, mode="exec")
    last_expr = None
    if tree.body and isinstance(tree.body[-1], ast.Expr):
        last_expr = ast.Expression(tree.body.pop(-1).value)
    # A `result` left by an earlier snippet is not this one's answer: it came
    # back days later as the result of a call that only printed.
    ns.pop("result", None)
    with contextlib.redirect_stdout(stdout):
        exec(compile(tree, "<office>", "exec"), ns)
        value = (eval(compile(last_expr, "<office>", "eval"), ns)
                 if last_expr is not None else ns.get("result"))
    try:
        json.dumps(value)
    except TypeError:
        value = repr(value)
    return {"ok": True, "result": value, "stdout": stdout.getvalue()[-4000:]}


def _seed(ns):
    ns.clear()
    ns.update({"attach": attach, "OfficeError": OfficeError, "json": json,
               "explore": explore, "probe": probe, "replace_all": replace_all,
               "count_text": count_text, "stories": stories,
               "final_text": final_text, "text_chunks": text_chunks,
               "doc_kind": doc_kind, "open_doc": open_doc, "new_doc": new_doc,
               "save_as": save_as, "close_doc": close_doc, "owned": owned,
               "status": status, "com_date": com_date, "backup": backup,
               "mark_ai": ai_mark.mark})
    import outlook
    ns.update({name: getattr(outlook, name) for name in OUTLOOK_HELPERS})
    import edit
    ns.update({name: getattr(edit, name) for name in edit.HELPERS})
    # The helpers need no import, but models write one anyway, under the
    # plugin's name: `from office_connector import new_doc` failed twice in a
    # row in one chat. Each such name now imports this module.
    for alias in IMPORT_ALIASES:
        sys.modules.setdefault(alias, sys.modules[__name__])


IMPORT_ALIASES = ("office_connector", "office_live", "office_helpers")

# Helpers a model guesses by analogy with new_mail. Each is new_doc(<host>).
_GUESSED_NEW = {"new_excel": "excel", "new_workbook": "excel", "new_word": "word",
                "new_document": "word", "new_ppt": "ppt", "new_powerpoint": "ppt",
                "new_presentation": "ppt"}


def exec_hint(e, ns=None):
    """A next step for the plain Python errors a snippet runs into.

    The kernel answered these with an empty hint, and the model retried the
    same mistake: a local model spent five calls on an import that does not
    exist, a tuple taken for a document and a helper named new_excel."""
    import difflib

    text = str(e)
    if isinstance(e, ModuleNotFoundError):
        return ("nothing to import: attach, new_doc, open_doc, save_as, new_mail, "
                "add_recipients and the other helpers are already defined in "
                "office_exec. Drop the import line.")
    if isinstance(e, NameError):
        name = getattr(e, "name", None) or (text.split("'")[1] if "'" in text else "")
        if name in _GUESSED_NEW:
            host = _GUESSED_NEW[name]
            return (f"there is no {name}(); a new {host} document is "
                    f"app, doc = new_doc({host!r}).")
        known = sorted(k for k in (ns or {}) if not k.startswith("_"))
        close = difflib.get_close_matches(name, known, n=3, cutoff=0.6)
        if close:
            return f"{name} is not defined here. Did you mean {', '.join(close)}?"
        return (f"{name} is not defined here. A variable from an earlier call "
                "exists only if that call succeeded; the helpers are attach, "
                "new_doc, open_doc, save_as, close_doc, new_mail, reply, forward, "
                "add_recipients, find_mail.")
    if isinstance(e, AttributeError) and text.startswith("'tuple' object"):
        return ("new_doc(), open_doc() and attach() return a pair: "
                "app, doc = new_doc('word'), then use doc. Outlook needs no attach: "
                "current_mail() is the open mail or draft (its whole text: m.Body), "
                "find_contact(), find_mail(), new_mail() and reply() are ready to call.")
    if isinstance(e, AttributeError) and "WordEditor" in text:
        return ("WordEditor belongs to the mail's window, not the mail: "
                "m.GetInspector.WordEditor. The draft's whole text is m.Body; change it "
                "with replace_all(m, [(old, new)]), insert_content(m, ...) and "
                "remove_content(m, contains=...).")
    if isinstance(e, ValueError) and "values to unpack" in text:
        return ("new_mail, reply, forward, current_mail and add_recipients return ONE "
                "object, the item with its readback: m = new_mail(...). Only attach, "
                "new_doc and open_doc return a pair (app, doc).")
    if "can not be converted to a COM object" in text:
        return ("an Office method got a Python value where it needs an Office object: "
                "pass ws.Range('A1:B5') rather than the string 'A1:B5', and doc rather "
                "than the (app, doc) pair.")
    if "-2147352565" in text or "Invalid index" in text:
        return ("an index Office does not have: Office collections count from 1 "
                "(Worksheets(1), Slides(1), Tables(1) is the first), or use the name, "
                "e.g. Worksheets('Summary'). Check .Count first.")
    if "requested member of the collection does not exist" in text:
        return ("an index past the end of a collection: Office counts from 1 "
                "and only what exists (check .Count first). In a new Word "
                "document add text with doc.Content.InsertAfter(text) and "
                "doc.Content.InsertParagraphAfter() instead of Paragraphs(n).")
    return ""


# The Outlook helpers live in outlook.py. They are already in the office_exec
# namespace, but a model that writes `from office import find_mail` anyway (it
# happened, twice in a row) should get the function, not an ImportError.
OUTLOOK_HELPERS = (
    "find_mail", "get_mail", "open_item", "current_mail", "summary",
    "new_mail", "reply", "forward", "add_attachment", "add_recipients", "folder",
    "calendar", "new_appointment", "resolve", "find_contact",
    "new_contact", "outlook_status", "readback",
    "free_busy", "find_meeting_times", "find_rooms", "working_hours",
    "has_teams")


def __getattr__(name):
    if name in OUTLOOK_HELPERS:
        import outlook
        return getattr(outlook, name)
    if name in ("insert_content", "remove_content", "edit_table"):
        import edit
        return getattr(edit, name)
    raise AttributeError(f"module 'office' has no attribute {name!r}")


def _describe_exception(e):
    hint = e.hint if isinstance(e, OfficeError) else exec_hint(e)
    if getattr(e, "hresult", None) == _CALL_REJECTED:
        hint = ("Office rejected the call — usually a modal dialog is open; "
                "ask the user to dismiss it, do not retry blindly")
    return {"ok": False, "error": f"{type(e).__name__}: {e}", "hint": hint}


_SOURCE_MTIME = None


def _source_changed():
    """True when office.py on disk is newer than the copy this daemon loaded.

    A long-lived daemon otherwise keeps serving the code it started with, so a
    skill update appears to do nothing — the exact trap that hid a COM fix for
    a month. We step aside instead; the client respawns us automatically.
    """
    if _SOURCE_MTIME is None:
        return False
    try:
        return os.path.getmtime(os.path.abspath(__file__)) != _SOURCE_MTIME
    except OSError:
        return False


def _handle(req, ns):
    op = req.get("op")
    if op != "ping" and _source_changed():
        return {"ok": False, "_stale": True,
                "error": "office.py changed on disk; restarting the daemon",
                "_stop": True}
    if op == "ping":
        return {"ok": True, "result": "pong"}
    if op == "reset":
        # Restart rather than just clearing variables, so the fresh daemon
        # also picks up any edits to office.py.
        return {"ok": True, "_stop": True,
                "result": "daemon restarting; the next call loads the current "
                          "office.py and a clean namespace"}
    if op == "stop":
        return {"ok": True, "result": "stopping", "_stop": True}
    if op != "exec":
        return {"ok": False, "error": f"unknown op {op!r}"}
    code = req.get("code", "")
    import snippet_fix
    code, fixed = snippet_fix.autofix(code, ns)
    refusal = refuse(code)          # on exactly what will run, after the fixes
    if refusal:
        return refusal
    try:
        begin_exec(code, ns)
        result = run_snippet(code, ns)
        marked = finish_exec(True)
        if marked:
            result["marked"] = marked
        fixed = list(fixed or []) + text_notes()
        if fixed:
            result["fixed"] = fixed
        return result
    except SyntaxError as e:
        finish_exec(False)
        return {"ok": False, "error": f"SyntaxError: {e}",
                "hint": "send plain Python; the last expression's value is "
                        "returned automatically"}
    except Exception as e:
        finish_exec(False)
        failed = _describe_exception(e)
        example = snippet_fix.example_for(failed["error"], failed.get("hint", ""))
        if example:
            failed["example"] = example
        fixed = list(fixed or []) + text_notes()
        if fixed:
            failed["fixed"] = fixed
        return failed


# The largest request or answer frame either side accepts. A snippet is a few
# kilobytes; anything near this is a bug or something other than our client.
MAX_FRAME_BYTES = 8 * 1024 * 1024


class _NotSent(Exception):
    """The request never reached a daemon (none running, stale daemon.json).
    Safe to start a daemon and send it again."""


class _NoAnswer(Exception):
    """The request WAS sent, but no answer came back. The code may have run,
    may still be running, or may have failed: the outcome is unknown, so the
    request must never be sent again."""


def _read_frame(sock):
    """One newline-terminated frame, at most MAX_FRAME_BYTES."""
    buf = b""
    while not buf.endswith(b"\n"):
        chunk = sock.recv(65536)
        if not chunk:
            break
        buf += chunk
        if len(buf) > MAX_FRAME_BYTES:
            raise ValueError(f"frame larger than {MAX_FRAME_BYTES} bytes")
    return buf


def _exclusive_listener():
    """A 127.0.0.1 listening socket no other process can bind over.

    On Windows a second socket with SO_REUSEADDR may otherwise bind the same
    port and receive our connections; SO_EXCLUSIVEADDRUSE rules that out."""
    import socket
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    exclusive = getattr(socket, "SO_EXCLUSIVEADDRUSE", None)
    if exclusive is not None:
        srv.setsockopt(socket.SOL_SOCKET, exclusive, 1)
    srv.bind(("127.0.0.1", 0))
    srv.listen(1)
    return srv


def _token_ok(given, token):
    """Constant-time token check."""
    import hmac
    return (isinstance(given, str) and isinstance(token, str)
            and hmac.compare_digest(given.encode("utf-8"), token.encode("utf-8")))


def _remove_info_if_ours(pid, token):
    """Delete daemon.json only when it still describes THIS daemon. A newer
    daemon may have replaced it; removing that one's file would orphan it."""
    try:
        with open(INFO_PATH, encoding="utf-8") as fh:
            info = json.load(fh)
    except (OSError, ValueError):
        return False
    if not isinstance(info, dict) or info.get("pid") != pid \
            or not _token_ok(info.get("token"), token):
        return False
    try:
        os.remove(INFO_PATH)
        return True
    except OSError:
        return False


def daemon_main():
    import contextlib
    import secrets
    import socket
    import time

    global _SOURCE_MTIME
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import pythoncom
    pythoncom.CoInitialize()

    try:
        _SOURCE_MTIME = os.path.getmtime(os.path.abspath(__file__))
    except OSError:
        _SOURCE_MTIME = None

    ns = {}
    _seed(ns)

    srv = _exclusive_listener()
    # Short accepts with a message pump between them: this thread receives
    # Excel's SheetChange events (ai_mark), and one that does not pump leaves
    # Excel stuck behind "waiting for another application to complete an OLE
    # action" whenever the user edits a cell between calls.
    srv.settimeout(0.05)
    port = srv.getsockname()[1]
    token = secrets.token_hex(16)
    pid = os.getpid()

    os.makedirs(RUNTIME_DIR, exist_ok=True)
    with open(INFO_PATH, "w", encoding="utf-8") as fh:
        json.dump({"port": port, "token": token, "pid": pid}, fh)

    last = time.time()
    try:
        while True:
            try:
                conn, _ = srv.accept()
            except socket.timeout:
                with contextlib.suppress(Exception):
                    pythoncom.PumpWaitingMessages()
                if time.time() - last > IDLE_EXIT_SECONDS:
                    return
                continue
            conn.settimeout(120)
            last = time.time()
            with conn:
                try:
                    req = json.loads(_read_frame(conn).decode("utf-8"))
                    resp = (_handle(req, ns) if _token_ok(req.get("token"), token)
                            else {"ok": False, "error": "bad token"})
                    conn.sendall((json.dumps(resp, ensure_ascii=False) + "\n")
                                 .encode("utf-8"))
                    if resp.get("_stop"):
                        return
                except Exception as e:
                    with contextlib.suppress(Exception):
                        conn.sendall((json.dumps({"ok": False, "error": str(e)})
                                      + "\n").encode("utf-8"))
    finally:
        with contextlib.suppress(Exception):
            srv.close()
        _remove_info_if_ours(pid, token)


REQUEST_TIMEOUT_SECONDS = 120.0


def _try_request(payload, timeout=None):
    """Send one frame and read the answer.

    Raises _NotSent when no daemon took the request (safe to send again) and
    _NoAnswer once it was sent and nothing came back (never send again)."""
    import socket
    try:
        with open(INFO_PATH, encoding="utf-8") as fh:
            info = json.load(fh)
        payload = dict(payload, token=info["token"])
        c = socket.create_connection(("127.0.0.1", info["port"]), timeout=5)
    except (OSError, ValueError, KeyError, TypeError) as e:
        raise _NotSent(str(e)) from e
    with c:
        try:
            c.sendall((json.dumps(payload) + "\n").encode("utf-8"))
        except OSError as e:
            # Part of it may have reached the daemon: treat it as sent.
            raise _NoAnswer(f"sending failed: {e}") from e
        c.settimeout(REQUEST_TIMEOUT_SECONDS if timeout is None else timeout)
        try:
            buf = _read_frame(c)
        except (OSError, ValueError) as e:
            raise _NoAnswer(str(e) or type(e).__name__) from e
    if not buf:
        raise _NoAnswer("the daemon closed the connection without an answer")
    try:
        return json.loads(buf.decode("utf-8"))
    except ValueError as e:
        raise _NoAnswer(f"unreadable answer: {e}") from e


def _unknown_outcome(why):
    return {"ok": False,
            "error": f"no answer from the office daemon ({why}); the call may "
                     "still be running - its outcome is UNKNOWN",
            "hint": "do not send the same code again: it may already have run "
                    "(text inserted twice, a second draft). Read the document "
                    "back to see what happened, then continue from there."}


def daemon_request(payload, _retried=False):
    """Send one request, auto-spawning the daemon if it is not running.

    A request is sent again only when the daemon provably did not run it:
    nobody was listening, or the daemon answered that its code is stale (it
    checks that before running anything) and is restarting. A timeout after
    sending is reported as an unknown outcome and never retried: resending
    would run the same edit twice.
    """
    import subprocess
    import time

    try:
        resp = _try_request(payload)
        if resp.get("_stale") and not _retried:
            time.sleep(0.3)                    # let it close the socket
            return daemon_request(payload, _retried=True)
        return resp
    except _NoAnswer as e:
        return _unknown_outcome(e)
    except _NotSent:
        pass                                   # not running, or stale info file
    flags = 0x08000000 | 0x00000200            # CREATE_NO_WINDOW | NEW_PROCESS_GROUP
    subprocess.Popen([sys.executable, os.path.abspath(__file__), "daemon"],
                     creationflags=flags, close_fds=True,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                     stderr=subprocess.DEVNULL)
    for _ in range(50):
        time.sleep(0.1)
        try:
            if _try_request({"op": "ping"}, timeout=5).get("ok"):
                break
        except (_NotSent, _NoAnswer):
            continue
    else:
        return {"ok": False, "error": "could not start the office daemon",
                "hint": "run 'office.py daemon' in a terminal to see why"}
    try:
        return _try_request(payload)
    except _NoAnswer as e:
        return _unknown_outcome(e)
    except _NotSent as e:
        return {"ok": False, "error": f"the office daemon went away: {e}",
                "hint": "the call was not run; it is safe to try once more"}


def cmd_daemon(a):
    daemon_main()


def cmd_daemon_op(a):
    resp = daemon_request({"op": a.cmd})
    if a.cmd == "reset" and resp.get("ok"):
        # Bring the replacement up now so the next real call is warm.
        daemon_request({"op": "ping"})
    emit(resp, 0 if resp.get("ok") else 1)


# ------------------------------------------------------------------- cli ---

def build_parser():
    p = argparse.ArgumentParser(
        prog="office.py",
        description="Read and edit the Office documents open on this machine.")
    sub = p.add_subparsers(dest="cmd", required=True)

    def with_name(sp):
        sp.add_argument("--name", help="document name (substring); "
                                       "default = the active document")
        return sp

    with_name(sub.add_parser("status", help="what is running and open"))
    sub.choices["status"].set_defaults(func=cmd_status)

    word = sub.add_parser("word").add_subparsers(dest="sub", required=True)
    with_name(word.add_parser("structure")).set_defaults(func=cmd_word_structure)
    t = with_name(word.add_parser("text"))
    t.add_argument("--max-chars", type=int, default=20000)
    t.add_argument("--offset", type=int, default=0)
    t.set_defaults(func=cmd_word_text)
    with_name(word.add_parser("selection")).set_defaults(func=cmd_word_selection)
    tr = with_name(word.add_parser("track"))
    tr.add_argument("state", choices=["on", "off", "status"], nargs="?",
                    default="status")
    tr.set_defaults(func=cmd_word_track)
    with_name(word.add_parser("revisions")).set_defaults(func=cmd_word_revisions)

    excel = sub.add_parser("excel").add_subparsers(dest="sub", required=True)
    with_name(excel.add_parser("sheets")).set_defaults(func=cmd_excel_sheets)
    r = with_name(excel.add_parser("read"))
    r.add_argument("--range", required=True,
                   help="Sheet1!A1:D50, Sheet1!used, or A1:D50")
    r.add_argument("--formulas", action="store_true")
    r.set_defaults(func=cmd_excel_read)
    wr = with_name(excel.add_parser("write"))
    wr.add_argument("--range", required=True)
    wr.add_argument("--values", required=True, help='2D JSON array: [[1,2]]')
    wr.add_argument("--formulas", action="store_true")
    wr.set_defaults(func=cmd_excel_write)

    ppt = sub.add_parser("ppt").add_subparsers(dest="sub", required=True)
    with_name(ppt.add_parser("outline")).set_defaults(func=cmd_ppt_outline)

    b = with_name(sub.add_parser("backup"))
    b.add_argument("--host", required=True, choices=list(HOSTS))
    b.set_defaults(func=cmd_backup)

    e = with_name(sub.add_parser("exec"))
    e.add_argument("--host", default="word", choices=list(HOSTS))
    e.add_argument("--code")
    e.add_argument("--code-file")
    e.add_argument("--warm", action="store_true",
                   help="run in the persistent daemon: variables survive "
                        "between calls, ~250ms instead of a cold attach")
    e.add_argument("--launch", action="store_true",
                   help="start the app if it is not running (ask first)")
    e.set_defaults(func=cmd_exec)

    sub.add_parser("daemon", help="run the warm daemon in the foreground "
                                  "(normally auto-spawned)").set_defaults(
        func=cmd_daemon)
    for op, helptext in (("reset", "drop the daemon's variables / stale COM refs"),
                         ("stop", "shut the daemon down")):
        sub.add_parser(op, help=helptext).set_defaults(func=cmd_daemon_op)

    return p


def main():
    args = build_parser().parse_args()
    try:
        args.func(args)
    except SystemExit:
        raise
    except OfficeError as e:
        fail(e, e.hint)
    except Exception as e:
        fail(f"{type(e).__name__}: {e}")


if __name__ == "__main__":
    main()
