# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Classic Outlook over COM: mail, calendar and contacts — compose, never send.

The approval model is the Outlook window itself. Everything here can READ the
mailbox and COMPOSE new items (mail, replies, forwards, appointments,
contacts), and then `.Display()` them in front of the user. Sending and saving
are refused outright: the human reviews the open item and presses Send or Save
themselves. Nothing the agent writes leaves the machine or lands in a folder
without that click.

Two layers enforce it:

* every Outlook object handed out is wrapped in `_Guarded`, which refuses the
  methods that send, save, delete or move (`Send`, `Save`, `Delete`, `Move`,
  `Close` — whose default argument SAVES — ...). Attribute reads, property
  sets on new drafts, and ordinary calls pass straight through;
* office.refuse() blocks reaching Outlook WITHOUT the wrapper
  (`Dispatch("Outlook.Application")`, `get_app("outlook")`) and any `.Send(`.

Both are a guard rail against accidental mistakes, not a security boundary:
the snippet is ordinary Python, and code written to get around them can always
find a raw COM object. They exist so that the natural thing to type is also the
safe thing.

Only classic Outlook (OUTLOOK.EXE) has a COM interface. The new Outlook
(olk.exe) has none, and nothing here can work with it.

Measured on a Windows machine with a Central European locale, because the obvious filter syntax
is wrong here:

* Jet date filters (`[ReceivedTime] >= '...'`) match local time exactly —
  124 of 124 in a seven-day test — but the date is read in the user's
  short-date order: on a dd/MM/yyyy machine '2026-12-01' meant 12 January.
  _jet_date writes it in that order.
* DASL date filters read the string as UTC and missed one message at the
  boundary; with a trailing `Z` they silently matched 11 913 of 11 965.
* So dates go through Jet, text through DASL (`LIKE`), chained: a Restrict on
  a restricted collection is allowed, mixing the two syntaxes in one is not.
"""

from __future__ import annotations

import datetime as _dt
import html as _html
import os
import re

import ai_mark
import office
from office import OfficeError

# Outlook constants (OlItemType / OlDefaultFolders / OlObjectClass).
OL_MAIL, OL_APPOINTMENT, OL_CONTACT = 0, 1, 2
CLASS_MAIL, CLASS_MEETING_REQUEST = 43, 53
CLASS_APPOINTMENT, CLASS_CONTACT = 26, 40
_READBACK_CLASSES = (CLASS_MAIL, CLASS_MEETING_REQUEST, CLASS_APPOINTMENT,
                     CLASS_CONTACT)
KINDS = {26: "appointment", 40: "contact",
         43: "mail", 45: "post", 46: "report", 49: "task_request",
         53: "meeting_request", 54: "meeting_cancellation",
         55: "meeting_declined", 56: "meeting_accepted",
         57: "meeting_tentative"}
FOLDERS = {"inbox": 6, "sent": 5, "drafts": 16, "deleted": 3, "outbox": 4,
           "calendar": 9, "contacts": 10, "tasks": 13, "junk": 23}

# Methods that send, persist, delete or move. `Close` is here because its
# argument defaults to olSave; `Copy` because it writes a copy into the folder.
BLOCKED_CALLS = {
    "Send", "Save", "SaveAs", "Delete", "PermanentlyDelete", "Move", "Copy",
    "Close", "Respond", "Execute", "Remove", "Quit", "MarkAsTask",
    "ClearTaskFlag", "AddToPFFavorites",
}
# An item's editor (item.GetInspector.WordEditor) is a Word document: there
# Find.Execute, Range.Copy / Move / Delete edit the draft's own text and are
# allowed (refusing Execute broke the model's Find on a meeting description).
# What leaves the draft is not: saving or closing it, mailing it, the
# envelope that would carry it, printing, macros.
WORD_BLOCKED_CALLS = {
    "Save", "SaveAs", "SaveAs2", "SaveAs3", "Close", "Quit", "SendMail",
    "SendForReview", "SendFax", "MailEnvelope", "PrintOut", "Run",
    "FollowHyperlink", "Merge", "InsertFile", "Revisions",
}
# Why a call is refused, where the generic hint would not say what to do.
_REFUSED_BECAUSE = {
    "Revisions": ("refused: reading the mail editor's Revisions hangs Outlook",
                  "a mail has no tracked changes: read its text with "
                  "m.GetInspector.WordEditor.Content.Text or final_text(range)"),
    "InsertFile": ("refused: Range.InsertFile in a mail editor puts the file on the "
                   "draft as an attachment (or inserts nothing)",
                   "insert text, HTML or a table with insert_content(m, html=..., "
                   "table=[[...]], after='a phrase of the paragraph before')"),
}
# Property sets that change an EXISTING item immediately, without a Save.
BLOCKED_SETS = {"UnRead", "FlagRequest", "FlagStatus", "Categories"}

# COM matches member names without regard to case under dynamic dispatch, so
# `m.send()` reaches Send: the guard compares lowercase names.
_BLOCKED_LOW = {n.lower(): n for n in BLOCKED_CALLS}
_WORD_BLOCKED_LOW = {n.lower(): n for n in WORD_BLOCKED_CALLS}
_BLOCKED_SETS_LOW = {n.lower() for n in BLOCKED_SETS}

_BLOCK_HINT = ("compose the item and call .Display() — the user reviews it in "
               "Outlook and presses Send or Save themselves. Nothing is sent, "
               "saved, moved or deleted from here.")


# ------------------------------------------------------------------ guard ---

def _is_com(value):
    return hasattr(value, "_oleobj_")


def _unwrap(value):
    if isinstance(value, _Composed):
        value = object.__getattribute__(value, "_item")
    if isinstance(value, _Guarded):
        return object.__getattribute__(value, "_o")
    if isinstance(value, (list, tuple)):
        return type(value)(_unwrap(v) for v in value)
    return value


def _wrap(value):
    if isinstance(value, (_Guarded, _Composed)) or value is None:
        return value
    if _is_com(value):
        return _Guarded(value)
    if callable(value):
        def call(*args, **kwargs):
            result = value(*[_unwrap(a) for a in args],
                           **{k: _unwrap(v) for k, v in kwargs.items()})
            return _wrap(result)
        call.__name__ = getattr(value, "__name__", "com_method")
        return call
    return value


class _Guarded:
    """Pass-through wrapper over an Outlook COM object that refuses the calls
    which send, save, delete or move. Everything it returns is wrapped too, so
    an item reached through a folder is as guarded as one from a helper."""

    __slots__ = ("_o", "_word")

    def __init__(self, obj):
        object.__setattr__(self, "_o", obj)
        object.__setattr__(self, "_word", None)

    def _is_word(self):
        word = object.__getattribute__(self, "_word")
        if word is None:
            word = ai_mark._typelib(object.__getattribute__(self, "_o")) == "Word"
            object.__setattr__(self, "_word", word)
        return word

    def __getattr__(self, name):
        low = name.lower()
        if low in _BLOCKED_LOW or low in _WORD_BLOCKED_LOW:
            word = self._is_word()
            blocked = _WORD_BLOCKED_LOW if word else _BLOCKED_LOW
            if low in blocked:
                name = blocked[low]
                if name in _REFUSED_BECAUSE:
                    raise OfficeError(*_REFUSED_BECAUSE[name])
                raise OfficeError(
                    f"refused: {'the editor' if word else 'Outlook'} .{name}() "
                    "is the user's call", _BLOCK_HINT)
        target = object.__getattribute__(self, "_o")
        if low == "add" and "folders" in type(target).__name__.lower():
            raise OfficeError("refused: creating a mail folder changes the "
                              "user's mailbox", _BLOCK_HINT)
        return _wrap(getattr(target, name))

    def __setattr__(self, name, value):
        if name.lower() == "trackrevisions" and self._is_word():
            raise OfficeError("refused: Track Changes in a mail editor",
                              "a mail is reviewed before Send, not through revisions; "
                              "edit it with insert_content / replace_all")
        if name.lower() in _BLOCKED_SETS_LOW:
            raise OfficeError(f"refused: setting {name} changes the user's "
                              "mailbox immediately", _BLOCK_HINT)
        setattr(object.__getattribute__(self, "_o"), name, _unwrap(value))

    def __call__(self, *args, **kwargs):
        target = object.__getattribute__(self, "_o")
        args = [_unwrap(a) for a in args]
        kwargs = {k: _unwrap(v) for k, v in kwargs.items()}
        if not callable(target):
            # Written the way COM is usually written, and meant that way:
            # Inspectors(1) is Inspectors.Item(1), and item.GetInspector() is
            # the property GetInspector (early-bound classes have no __call__).
            if args and hasattr(target, "Item"):
                return _wrap(target.Item(*args, **kwargs))
            if not args and not kwargs:
                return self
        return _wrap(target(*args, **kwargs))

    def __iter__(self):
        for item in object.__getattribute__(self, "_o"):
            yield _wrap(item)

    def __len__(self):
        return object.__getattribute__(self, "_o").Count

    def __bool__(self):
        return True

    def __repr__(self):
        # A mail, meeting or contact prints as its readback, so a snippet that
        # ends with the item it just composed already shows the proof — the
        # model does not hand-write COM reads to verify (and guess property
        # names like `Recipients.Account`, which is what it did before).
        try:
            if object.__getattribute__(self, "_o").Class in _READBACK_CLASSES:
                import json
                return json.dumps(readback(self), ensure_ascii=False, default=str)
        except Exception:
            pass
        return f"<guarded {object.__getattribute__(self, '_o')!r}>"


class _Composed(dict):
    """What new_mail, reply and forward return: the readback as a plain dict,
    so `print(json.dumps(m))` works (a model did exactly that and got
    "_Guarded is not JSON serializable" — after the draft had opened), with
    the guarded Outlook item behind it for everything else: m.Subject,
    m.Attachments, add_attachment(m, ...), and a refused m.Send()."""

    def __init__(self, guarded, chars=300):
        super().__init__(readback(guarded, chars=chars))
        object.__setattr__(self, "_item", guarded)
        object.__setattr__(self, "_chars", chars)

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return getattr(object.__getattribute__(self, "_item"), name)

    def __setattr__(self, name, value):
        setattr(object.__getattribute__(self, "_item"), name, value)

    def __repr__(self):
        try:
            import json
            return json.dumps(readback(self, chars=object.__getattribute__(self, "_chars")),
                              ensure_ascii=False, default=str)
        except Exception:
            return dict.__repr__(self)


def _source_item(item, entry_id):
    """The raw item to reply to or forward: an entry_id string (positional or
    entry_id=), a guarded item, or a find_mail/get_mail row with an entry_id."""
    item = entry_id if item is None else item
    if isinstance(item, dict) and not isinstance(item, _Composed) and item.get("entry_id"):
        item = item["entry_id"]
    if item is None:
        raise OfficeError("no message to answer: pass its entry_id",
                          "reply(entry_id, body=...) — the entry_id comes from find_mail")
    return _raw_ns().GetItemFromID(item) if isinstance(item, str) else _unwrap(item)


# ---------------------------------------------------------------- attach ---

def _raw_app():
    w = office._win32()
    try:
        raw = w.GetActiveObject("Outlook.Application")
    except Exception as e:
        code = getattr(e, "hresult", None) or (e.args[0] if e.args else None)
        if code == office._MK_E_UNAVAILABLE:
            raise OfficeError(
                "classic Outlook is not running",
                "Ask the user to open Outlook. Only classic Outlook "
                "(OUTLOOK.EXE) can be driven; the new Outlook (olk.exe) has no "
                "COM interface. Never start Outlook on your own initiative.")
        # Anything else is NOT "not running" — saying so sent the agent off
        # asking the user to open an Outlook that was open all along.
        raise OfficeError(
            f"could not attach to Outlook: {e}",
            "Outlook is probably running but busy or showing a dialog; ask "
            "the user to check it, then call office_reset and retry once.")
    return office._early_bind(w, raw)


def _raw_ns():
    return _raw_app().GetNamespace("MAPI")


def attach_outlook():
    """(app, namespace), both guarded. office.attach("outlook") lands here."""
    app = _raw_app()
    return _Guarded(app), _Guarded(app.GetNamespace("MAPI"))


def folder(name="inbox"):
    """A default folder by name ("inbox", "sent", "drafts", "calendar",
    "contacts", ...) or a path under the default store, e.g. "Inbox/Projects"."""
    return _Guarded(_raw_folder(name))


def _raw_folder(name):
    ns = _raw_ns()
    key = str(name).lower()
    if key in FOLDERS:
        return ns.GetDefaultFolder(FOLDERS[key])
    parts = [p for p in re.split(r"[\\/]", str(name)) if p]
    root = ns.GetDefaultFolder(FOLDERS["inbox"]).Parent
    current = root
    for part in parts:
        match = None
        for child in current.Folders:
            if child.Name.lower() == part.lower():
                match = child
                break
        if match is None:
            names = [c.Name for c in current.Folders]
            raise OfficeError(f"no folder {part!r} under {current.Name!r}",
                              f"available: {names}")
        current = match
    return current


# --------------------------------------------------------------- helpers ---

def _iso(value):
    try:
        return value.replace(tzinfo=None).isoformat(sep=" ", timespec="minutes")
    except Exception:
        return str(value) if value is not None else None


def _strftime_pattern(windows_pattern):
    """A Windows short-date pattern ("dd/MM/yyyy", "yyyy. MM. dd.") as a
    strftime one."""
    text = windows_pattern.replace("'", "").replace("%", "%%")

    def token(m):
        t = m.group()
        if t[0] == "y":
            return "%y" if len(t) == 2 else "%Y"
        return "%m" if t[0] == "M" else "%d"
    return re.sub(r"y+|M+|d+", token, text)


_SHORT_DATE = []


def _short_date():
    """strftime pattern of the user's Windows short date, read once."""
    if not _SHORT_DATE:
        pattern = "%Y-%m-%d"
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(80)
            if ctypes.windll.kernel32.GetLocaleInfoEx(None, 0x1F, buf, 80):  # LOCALE_SSHORTDATE
                pattern = _strftime_pattern(buf.value)
        except Exception:
            pass
        _SHORT_DATE.append(pattern)
    return _SHORT_DATE[0]


def _jet_date(value):
    """Jet filter literal, in the user's own short-date order.

    Outlook reads the literal through the Windows locale: on a dd/MM/yyyy
    machine '2026-12-01' was taken as 12 January, so every window ending on
    a day up to the 12th came back empty (measured: a one-day calendar()
    found 0 of 4 meetings; '01/12/2026' found all 4)."""
    if isinstance(value, str):
        value = _dt.datetime.fromisoformat(value)
    return value.strftime(_short_date() + " %H:%M")


def _dasl_quote(text):
    return str(text).replace("'", "''")


def _sender_email(item):
    try:
        if item.SenderEmailType == "EX":
            user = item.Sender.GetExchangeUser()
            if user is not None:
                return user.PrimarySmtpAddress
        return item.SenderEmailAddress
    except Exception:
        return None


def summary(item):
    """A small, context-friendly description of a mail item — no body."""
    raw = _unwrap(item)
    out = {"entry_id": getattr(raw, "EntryID", None)}
    try:
        out["kind"] = KINDS.get(raw.Class, f"class {raw.Class}")
    except Exception:
        pass
    for key, attr in (("subject", "Subject"), ("sender", "SenderName"),
                      ("to", "To"), ("cc", "CC")):
        try:
            out[key] = getattr(raw, attr)
        except Exception:
            pass
    out["sender_email"] = _sender_email(raw)
    for key, attr in (("received", "ReceivedTime"), ("sent", "SentOn")):
        try:
            out[key] = _iso(getattr(raw, attr))
        except Exception:
            pass
    try:
        out["unread"] = bool(raw.UnRead)
        out["read"] = not out["unread"]     # both: a model filtered on "read" and got none
        out["attachments"] = [a.FileName for a in raw.Attachments]
    except Exception:
        pass
    return out


def _recipients_readback(raw):
    """Every recipient with its resolved SMTP address. Recipients is a
    collection: 1-based .Item(i), never an attribute like `.Account`."""
    kinds = ({1: "required", 2: "optional", 3: "resource"}
             if raw.Class == CLASS_APPOINTMENT else {1: "to", 2: "cc", 3: "bcc"})
    out = []
    for i in range(1, raw.Recipients.Count + 1):
        r = raw.Recipients.Item(i)
        email = None
        try:
            user = r.AddressEntry.GetExchangeUser() if r.AddressEntry else None
            email = user.PrimarySmtpAddress if user else r.Address
        except Exception:
            email = getattr(r, "Address", None)
        out.append({"type": kinds.get(r.Type, r.Type), "name": r.Name,
                    "email": email, "resolved": bool(r.Resolved)})
    return out


def readback(item, chars=300):
    """Proof of what an item actually contains — the verification step, done.

    For a composed mail: recipients resolved to SMTP addresses (and any that
    did NOT resolve), subject, attachments, the start of the text, and whether
    it has been sent or saved (it never is, from here). For an appointment:
    times, location and attendees; for a contact: name and address. Ending a
    snippet with the item prints this automatically.
    """
    raw = _unwrap(item)
    cls = raw.Class
    out = {"kind": KINDS.get(cls, f"class {cls}")}
    if cls == CLASS_CONTACT:
        out.update(name=raw.FullName, email=raw.Email1Address,
                   company=raw.CompanyName)
        return out
    out["subject"] = raw.Subject
    recipients = _recipients_readback(raw)
    out["recipients"] = recipients
    out["unresolved"] = [r["name"] for r in recipients if not r["resolved"]]
    if cls == CLASS_APPOINTMENT:
        out.update(start=_iso(raw.Start), end=_iso(raw.End),
                   location=raw.Location,
                   meeting=raw.MeetingStatus == 1,
                   teams=has_teams(raw))
        try:
            stored = bool(raw.EntryID)          # empty until sent or saved
        except Exception:
            stored = False
        if not stored:
            out["status"] = ("NOT sent: open in Outlook for the user to review; "
                             "the user presses Send" if out["meeting"] else
                             "NOT saved: open in Outlook; the user presses Save")
    else:
        out["attachments"] = [a.FileName for a in raw.Attachments]
        try:
            out["sent"] = bool(raw.Sent)
        except Exception:
            pass
        if not out.get("sent"):
            # Said in so many words: a model told the user "I have sent it"
            # when the draft was only open on screen.
            out["status"] = ("NOT sent: open in Outlook for the user to review; "
                             "the user presses Send")
    body = (raw.Body or "").strip()
    out["text_start"] = body[:chars]
    out["text_chars"] = len(body)
    return out


# ------------------------------------------------------------------ mail ---

def find_mail(query=None, sender=None, folder_name="inbox", since_days=None,
              since=None, until=None, unread=None, limit=20):
    """Search one folder, newest first. Returns summaries, never bodies.

    query    words in the subject or body (LIKE, case-insensitive)
    sender   part of the sender's name or address
    since_days / since / until   date window, local time
    unread   True / False / None
    """
    items = _raw_folder(folder_name).Items
    items.Sort("[ReceivedTime]", True)
    if since_days is not None and since is None:
        since = _dt.datetime.now() - _dt.timedelta(days=since_days)
    if since is not None:
        items = items.Restrict(f"[ReceivedTime] >= '{_jet_date(since)}'")
    if until is not None:
        items = items.Restrict(f"[ReceivedTime] < '{_jet_date(until)}'")
    if unread is not None:
        items = items.Restrict(f"[UnRead] = {'True' if unread else 'False'}")
    if query:
        q = _dasl_quote(query)
        items = items.Restrict(
            '@SQL=("urn:schemas:httpmail:subject" LIKE \'%' + q + '%\' OR '
            '"urn:schemas:httpmail:textdescription" LIKE \'%' + q + '%\')')
    if sender:
        # For an Exchange sender, fromemail holds an X500 path
        # (/O=EXCHANGELABS/...), not the SMTP address — a search by e-mail
        # found 36 of 890 here. PR_SENDER_SMTP_ADDRESS (0x5D01001F) has it.
        s = _dasl_quote(sender)
        items = items.Restrict(
            '@SQL=("urn:schemas:httpmail:fromname" LIKE \'%' + s + '%\' OR '
            '"urn:schemas:httpmail:fromemail" LIKE \'%' + s + '%\' OR '
            '"http://schemas.microsoft.com/mapi/proptag/0x5D01001F" LIKE '
            '\'%' + s + '%\')')
    items.Sort("[ReceivedTime]", True)
    # Every item comes back, labelled with its kind. Filtering to plain mail
    # here silently dropped meeting responses and delivery reports, so the
    # count no longer matched what the user sees in the folder.
    found, item = [], items.GetFirst()
    while item is not None and len(found) < limit:
        try:
            found.append(summary(item))
        except Exception:
            pass
        item = items.GetNext()
    return found


def get_mail(entry_id, max_chars=4000):
    """One message with its plain-text body (truncated), as a dict."""
    raw = _raw_ns().GetItemFromID(entry_id)
    out = summary(raw)
    body = raw.Body or ""
    out["body"] = body[:max_chars]
    out["body_truncated"] = len(body) > max_chars
    return out


def open_item(entry_id):
    """The guarded item itself, to reply to or forward."""
    return _Guarded(_raw_ns().GetItemFromID(entry_id))


def current_mail(max_chars=300):
    """What the user is looking at: the open item window (a mail, or a
    meeting being composed), else the first selected item in the main
    window. None if nothing.

    Like new_mail's answer it is both: a dict with the readback (subject,
    recipients, times, text_start — the first `max_chars` characters of the
    text) and the guarded item itself (c.Body, c.GetInspector.WordEditor).
    Models used it both ways — c.get("subject") and c.Body — and
    current_mail(max_chars=...) raised a TypeError."""
    app = _raw_app()
    item = None
    try:
        inspector = app.ActiveInspector()
        if inspector is not None:
            item = inspector.CurrentItem
    except Exception:
        pass
    if item is None:
        try:
            explorer = app.ActiveExplorer()
            if explorer is not None and explorer.Selection.Count:
                item = explorer.Selection(1)
        except Exception:
            pass
    if item is None:
        return None
    guarded = _Guarded(item)
    try:
        return _Composed(guarded, chars=max_chars)
    except Exception:
        return guarded                              # an item readback cannot read


def _text_to_html(text):
    paragraphs = [p for p in re.split(r"\n\s*\n", str(text).strip()) if p]
    return "".join(
        "<p>" + _html.escape(p).replace("\n", "<br>") + "</p>" for p in paragraphs)


# Outlook's own default body font, so inserted text does not look pasted in.
_FONT = 'font-family:Aptos,Calibri,Arial,sans-serif;font-size:11pt'


def _fragment(body=None, html=None):
    """The inserted text as one <div>. With AI-text marking on, the div also
    carries the mark; Outlook's editor applies it to every paragraph, list
    item and run inside (checked against a live draft)."""
    if html is None and body is None:
        return ""
    inner = office.fix_text(html if html is not None else _text_to_html(body))
    style = _FONT + (";" + ai_mark.css() if ai_mark.enabled() else "")
    return f'<div style="{style}">{inner}</div>'


def _insert_top(raw_item, fragment):
    """Put our text at the top of the body, above the signature and any quoted
    message, without disturbing either."""
    if not fragment:
        return
    current = raw_item.HTMLBody or ""
    match = re.search(r"<body[^>]*>", current, re.IGNORECASE)
    if match:
        raw_item.HTMLBody = current[:match.end()] + fragment + current[match.end():]
    else:
        raw_item.HTMLBody = fragment + current


def _attach(raw_item, attachments):
    for path in attachments or ():
        path = os.path.abspath(path)
        if not os.path.isfile(path):
            raise OfficeError(f"attachment not found: {path}",
                              "give an absolute path to an existing file")
        raw_item.Attachments.Add(path)


def _recipients(raw_item, to=None, cc=None, bcc=None):
    def join(value):
        return "; ".join(value) if isinstance(value, (list, tuple)) else value
    if to:
        raw_item.To = join(to)
    if cc:
        raw_item.CC = join(cc)
    if bcc:
        raw_item.BCC = join(bcc)
    try:
        raw_item.Recipients.ResolveAll()
    except Exception:
        pass


def new_mail(to=None, subject="", body=None, html=None, cc=None, bcc=None,
             attachments=(), display=True):
    """Compose a new message and open it for the user to review and send.

    body  plain text (paragraphs on blank lines), or
    html  HTML for real formatting: <b>, <ul>, <table>, links.
    With display=True the window opens first, so Outlook inserts the user's
    signature, and the text goes above it.
    """
    raw = _raw_app().CreateItem(OL_MAIL)
    raw.BodyFormat = 2                                   # olFormatHTML
    _recipients(raw, to, cc, bcc)
    raw.Subject = subject or ""
    if display:
        raw.Display(False)
    _insert_top(raw, _fragment(body, html))
    _attach(raw, attachments)
    return _Composed(_Guarded(raw))


def reply(item=None, body=None, html=None, reply_all=True, attachments=(),
          display=True, entry_id=None, cc=None, bcc=None):
    """Reply to `item` — an entry_id (also as entry_id=), a find_mail row or a
    guarded item — on its thread, to everyone on it by default (reply_all=
    False answers the sender alone). The quoted original and the signature
    are kept; the new text goes on top. Use this, not new_mail, to answer a
    message. cc=/bcc= add people next to the thread's own recipients. The
    draft opens for the user, who can still drop a recipient."""
    raw_src = _source_item(item, entry_id)
    raw = raw_src.ReplyAll() if reply_all else raw_src.Reply()
    _add_recipients(raw, cc=cc, bcc=bcc)
    if display:
        raw.Display(False)
    _insert_top(raw, _fragment(body, html))
    _attach(raw, attachments)
    return _Composed(_Guarded(raw))


def forward(item=None, to=None, body=None, html=None, attachments=(), display=True,
            entry_id=None, cc=None, bcc=None):
    raw_src = _source_item(item, entry_id)
    raw = raw_src.Forward()
    _recipients(raw, to, cc, bcc)
    if display:
        raw.Display(False)
    _insert_top(raw, _fragment(body, html))
    _attach(raw, attachments)
    return _Composed(_Guarded(raw))


def add_attachment(item, path):
    _attach(_unwrap(item), [path])
    return [a.FileName for a in _unwrap(item).Attachments]


_RECIPIENT_TYPES = (("to", 1), ("cc", 2), ("bcc", 3))   # olTo/olCC/olBCC; meeting: required/optional


def _split_names(value):
    """"A; B", ["A", "B"] or "A" -> ["A", "B"]: Outlook's own separator works too."""
    names = []
    for entry in _as_list(value):
        names += [n.strip() for n in re.split(r"[;\n]", str(entry)) if n.strip()]
    return names


def _add_recipients(raw, to=None, cc=None, bcc=None):
    """Add recipients next to the ones already there (never replace them)."""
    if raw.Class == CLASS_APPOINTMENT and bcc:
        raise OfficeError("a meeting has no BCC",
                          "use cc= for optional attendees, or ask the user")
    have = set()
    for r in _recipients_readback(raw):
        have.update(str(v).strip().lower() for v in (r["name"], r["email"]) if v)
    before = raw.Recipients.Count
    for (kind, olkind), value in zip(_RECIPIENT_TYPES, (to, cc, bcc)):
        for name in _split_names(value):
            if name.lower() in have:
                continue
            raw.Recipients.Add(name).Type = olkind
            have.add(name.lower())
    try:
        raw.Recipients.ResolveAll()
    except Exception:
        pass
    # "Jane Doe" may resolve to "Dr Jane Doe", who is already on it: drop the
    # new copy, keyed on the resolved address.
    readback_rows = _recipients_readback(raw)
    seen = set()
    for i, row in enumerate(readback_rows, start=1):
        key = str(row["email"] or row["name"]).strip().lower()
        if key in seen and i > before:
            row["_drop"] = True
        seen.add(key)
    for i in range(len(readback_rows), before, -1):
        if readback_rows[i - 1].get("_drop"):
            raw.Recipients.Remove(i)


def add_recipients(item=None, to=None, cc=None, bcc=None):
    """Add To, CC or BCC to a mail that is already composed: the one new_mail,
    reply or forward returned, or — with no item — the one open on screen
    (current_mail()). The recipients already on it stay; a name or address
    already there is not added twice. Names resolve through the address book,
    as in new_mail. On a meeting, to= adds required and cc= optional
    attendees. Returns the readback: check `unresolved`.

    The user asked "put X on CC" after the draft opened: one call,
    add_recipients(cc="X"), not Recipients.Add by hand."""
    if item is None:
        item = current_mail()
        if item is None:
            raise OfficeError("no mail is open or selected in Outlook",
                              "pass the item new_mail/reply/forward returned")
    raw = _unwrap(item)
    _add_recipients(raw, to, cc, bcc)
    return _Composed(_Guarded(raw))


# -------------------------------------------------------------- calendar ---

def calendar(start=None, end=None, days=7, limit=50):
    """Appointments overlapping [start, end), recurring ones expanded."""
    start = (_dt.datetime.fromisoformat(start) if isinstance(start, str)
             else start or _dt.datetime.now().replace(hour=0, minute=0,
                                                       second=0, microsecond=0))
    end = (_dt.datetime.fromisoformat(end) if isinstance(end, str)
           else end or start + _dt.timedelta(days=days))
    items = _raw_folder("calendar").Items
    # Order matters: Sort, then IncludeRecurrences, then Restrict — otherwise
    # recurring meetings show up once, at their first occurrence.
    items.Sort("[Start]")
    items.IncludeRecurrences = True
    items = items.Restrict(f"[Start] < '{_jet_date(end)}' AND "
                           f"[End] > '{_jet_date(start)}'")
    out, item = [], items.GetFirst()
    while item is not None and len(out) < limit:
        try:
            out.append({
                "subject": item.Subject, "start": _iso(item.Start),
                "end": _iso(item.End), "location": item.Location,
                "organizer": item.Organizer, "all_day": bool(item.AllDayEvent),
                "recurring": bool(item.IsRecurring),
                "busy_status": item.BusyStatus, "entry_id": item.EntryID,
            })
        except Exception:
            pass
        item = items.GetNext()
    return out


def new_appointment(subject, start, end=None, minutes=60, location=None,
                    body=None, html=None, attendees=None, optional=None,
                    room=None, teams=False, reminder_minutes=15, display=True):
    """Compose an appointment — or, with attendees, a meeting request — and
    open it for the user. They press Send (meeting) or Save (appointment).

    attendees / optional   names or addresses (required / optional)
    room      a meeting room: its name, address or a find_rooms() row. It is
              invited as a resource, so Exchange books it when the user sends,
              and Outlook shows it as the location.
    html      a formatted description (links, lists, bold) — rebuilt in the
              item's editor; body= is plain text
    teams     True adds a Teams meeting through the Teams add-in's own button,
              unless Outlook already added one (some set-ups add Teams to
              every meeting with attendees). The readback's `teams` says
              whether the link is really there.
    """
    start = _dt.datetime.fromisoformat(start) if isinstance(start, str) else start
    if end is None:
        end = start + _dt.timedelta(minutes=minutes)
    elif isinstance(end, str):
        end = _dt.datetime.fromisoformat(end)
    raw = _raw_app().CreateItem(OL_APPOINTMENT)
    raw.Subject = subject
    # com_date: a plain datetime arrives one UTC offset early (10:00 -> 09:00).
    raw.Start = office.com_date(start)
    raw.End = office.com_date(end)
    room_row = _room_row(room) if room else None
    if location:
        raw.Location = location
    if reminder_minutes is not None:
        raw.ReminderSet = True
        raw.ReminderMinutesBeforeStart = reminder_minutes
    invited = [(p, 1) for p in _as_list(attendees)] + \
              [(p, 2) for p in _as_list(optional)]
    if room_row:
        invited.append((room_row["email"] or room_row["name"], 3))
    if invited:
        raw.MeetingStatus = 1                              # olMeeting
        for person, kind in invited:
            raw.Recipients.Add(person).Type = kind         # 1 req, 2 opt, 3 resource
        raw.Recipients.ResolveAll()
    if body is not None and html is None:
        raw.Body = body
    if display:
        raw.Display(False)
    shown = (raw.Location or "").lower() if room_row else ""
    if room_row and not location and not any(
            x and x.lower() in shown for x in (room_row["name"], room_row.get("email"))):
        # Outlook writes an invited room into Location itself; setting it as
        # well showed the room twice ("Room 2; Room 2"), so only fill a gap.
        raw.Location = "; ".join(x for x in (raw.Location, room_row["name"]) if x)
    # Teams first: the add-in rewrites the whole body when it adds the join
    # block, which dropped a link written before it and turned the mark into
    # a plain underline. Text written afterwards goes above the block intact.
    teams_note = None
    if teams:
        teams_note = _add_teams(raw) if display else (
            "not added: the item was not displayed (display=False)")
    description = None
    if html is not None:
        description = _write_description(raw, html, displayed=display)
    out = _Composed(_Guarded(raw))
    if description:
        out["description"] = description
    if teams:
        out["teams_note"] = teams_note
        if not out.get("teams"):
            out["status"] = out.get("status", "") + (
                " — Teams link NOT added: ask the user to press 'Teams meeting'"
                " in the ribbon before sending")
    return out


def _as_list(value):
    if not value:
        return []
    return list(value) if isinstance(value, (list, tuple)) else [value]


def _write_description(raw, html, displayed=True):
    """A rich description. AppointmentItem has no HTMLBody, and the open
    item's Word editor silently ignores Range.InsertFile of an .htm (measured:
    returns, inserts nothing). So the HTML is parsed here and rebuilt with
    Word calls — paragraphs, bold/italic/underline, bullet and numbered
    lists, clickable links. Without an open window the text goes in plain
    and the answer says so."""
    blocks = _html_blocks(html)
    if displayed:
        try:
            doc = raw.GetInspector.WordEditor
            _blocks_to_word(doc, blocks)
            return "formatted"
        except Exception:
            pass
    lines = []
    for block in blocks:
        text = "".join(t if not href or href == t else f"{t} ({href})"
                       for t, _, href in block["runs"])
        lines.append(("• " if block["list"] else "") + text.replace("\v", "\n"))
    raw.Body = "\n".join(lines)
    return "plain text (the formatted route was not available)"


def _html_blocks(html):
    """Simple HTML as paragraphs of runs: [{"list": None|"ul"|"ol",
    "runs": [(text, {"b","i","u"}, href)]}]. Enough for a description:
    p, div, br, h1-h6, b/strong, i/em, u, a, ul/ol/li, tr/td."""
    html = office.fix_text(html)
    from html.parser import HTMLParser

    blocks, lists, style, links = [], [], {"b": 0, "i": 0, "u": 0}, []
    current = {"list": None, "runs": []}

    def new_block(list_kind=None):
        nonlocal current
        if current["runs"]:
            blocks.append(current)
        current = {"list": list_kind, "runs": []}

    class Parser(HTMLParser):
        def handle_starttag(self, tag, attrs):
            if tag in ("p", "div", "tr", "ul", "ol") or tag[:1] == "h" and tag[1:].isdigit():
                new_block(lists[-1] if lists and tag not in ("ul", "ol") else None)
                if tag in ("ul", "ol"):
                    lists.append(tag)
                if tag[:1] == "h" and tag[1:].isdigit():
                    style["b"] += 1
                    current["h"] = int(tag[1:])
            elif tag == "li":
                new_block(lists[-1] if lists else "ul")
            elif tag == "br":
                current["runs"].append(("\v", frozenset(), None))
            elif tag in ("b", "strong"):
                style["b"] += 1
            elif tag in ("i", "em"):
                style["i"] += 1
            elif tag == "u":
                style["u"] += 1
            elif tag == "a":
                links.append(dict(attrs).get("href"))
            elif tag == "td" and current["runs"]:
                current["runs"].append(("\t", frozenset(), None))

        def handle_endtag(self, tag):
            if tag in ("ul", "ol"):
                if lists:
                    lists.pop()
                new_block(lists[-1] if lists else None)
            elif tag in ("p", "div", "li", "tr") or tag[:1] == "h" and tag[1:].isdigit():
                new_block(lists[-1] if lists and tag != "li" else None)
                if tag[:1] == "h" and tag[1:].isdigit():
                    style["b"] = max(0, style["b"] - 1)
            elif tag in ("b", "strong", "i", "em", "u"):
                key = {"strong": "b", "em": "i"}.get(tag, tag)
                style[key] = max(0, style[key] - 1)
            elif tag == "a" and links:
                links.pop()

        def handle_data(self, data):
            text = re.sub(r"\s+", " ", data)
            if not current["runs"] or current["runs"][-1][0].endswith(("\v", "\t")):
                text = text.lstrip()
            if text:
                fmt = frozenset(k for k, v in style.items() if v)
                current["runs"].append((text, fmt, links[-1] if links else None))

    parser = Parser(convert_charrefs=True)
    parser.feed(html)
    parser.close()
    new_block()
    for block in blocks:
        if block["runs"]:
            t, fmt, href = block["runs"][-1]
            block["runs"][-1] = (t.rstrip(" "), fmt, href)
    return [b for b in blocks if "".join(r[0] for r in b["runs"]).strip()]


def _blocks_to_word(doc, blocks, at=0, mark=None, styles=False):
    """Write the blocks into a Word document (an Outlook item's editor) at
    character position `at` (default: the top), then format by offset. Ends
    with a paragraph mark, so whatever followed (the signature, a Teams block,
    the rest of the document) stays below, untouched. Returns the position
    just after the inserted text.

    mark    put the AI mark on the inserted text (default: when marking is on)
    styles  give the paragraphs Word styles: Heading n for <hn>, Normal for the
            rest, so text inserted above a heading does not become one"""
    text = "".join("".join(r[0] for r in b["runs"]) + "\r" for b in blocks)
    if not text:
        return at
    doc.Range(at, at).InsertBefore(text)
    end = at + len(text)
    runs, lists, heads, pos = [], [], [], at
    for block in blocks:
        start = pos
        for t, fmt, href in block["runs"]:
            if fmt or href:
                runs.append((pos, pos + len(t), fmt, href))
            pos += len(t)
        pos += 1                                           # the paragraph mark
        heads.append((block.get("h"), start, pos))
        # consecutive list paragraphs of one kind become one list
        if block["list"] and lists and lists[-1][0] == block["list"] \
                and lists[-1][2] == start:
            lists[-1] = (block["list"], lists[-1][1], pos)
        elif block["list"]:
            lists.append((block["list"], start, pos))
    if styles:
        doc.Range(at, end).Style = -1                      # wdStyleNormal
        for level, a, b in heads:
            if level:
                doc.Range(a, b).Style = -1 - min(level, 9)  # wdStyleHeading1 = -2
    # Lists and fonts add no characters; a hyperlink does (its field code),
    # so links go last and back to front, keeping every offset valid.
    for kind, a, b in lists:
        fmt = doc.Range(a, b).ListFormat
        fmt.ApplyNumberDefault() if kind == "ol" else fmt.ApplyBulletDefault()
    for a, b, fmt, _ in runs:
        rng = doc.Range(a, b)
        if "b" in fmt:
            rng.Font.Bold = True
        if "i" in fmt:
            rng.Font.Italic = True
        if "u" in fmt:
            rng.Font.Underline = 1
    growth = 0
    for a, b, _, href in sorted(runs, key=lambda r: -r[0]):
        if href:
            before = doc.Content.End
            doc.Hyperlinks.Add(doc.Range(a, b), href)
            growth += doc.Content.End - before
    end += growth
    if ai_mark.enabled() if mark is None else mark:
        ai_mark.mark_outlook(doc.Range(at, end))
    return end


# ------------------------------------------------------------------ Teams ---

# A Teams join link, old (l/meetup-join) and new (meet/<id>) form.
_TEAMS_LINK = re.compile(r"teams\.microsoft\.com/(l/meetup-join|meet/)", re.I)
_TEAMS_WAIT_SECONDS = 25

# There is no Outlook object-model call that adds a Teams meeting: the Teams
# add-in does it from its ribbon button, so this presses that button through
# UI Automation. Matching by name covers the English and Hungarian ribbon.
_TEAMS_PS = r"""
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$w = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]%d)
$c = New-Object Windows.Automation.PropertyCondition(
  [Windows.Automation.AutomationElement]::ControlTypeProperty,
  [Windows.Automation.ControlType]::Button)
$b = $w.FindAll([Windows.Automation.TreeScope]::Descendants, $c) |
  Where-Object { $_.Current.Name -match '(?i)teams.*(meeting|megbesz|rtekezlet)|^(?i)(meeting|megbesz|rtekezlet).*teams' } |
  Select-Object -First 1
if (-not $b) { 'no-button'; exit }
$b.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
'invoked: ' + $b.Current.Name
"""


def has_teams(item):
    """True if the item's text carries a Teams join link."""
    try:
        return bool(_TEAMS_LINK.search(_unwrap(item).Body or ""))
    except Exception:
        return False


def _inspector_hwnd(raw):
    inspector = raw.GetInspector
    try:
        import pythoncom
        import win32com.axcontrol  # noqa: F401  registers PyIOleWindow
        ole = inspector._oleobj_.QueryInterface(pythoncom.IID_IOleWindow)
        return ole.GetWindow()
    except Exception:
        pass
    import win32gui
    caption = inspector.Caption
    found = []

    def visit(hwnd, _):
        if (win32gui.GetClassName(hwnd) == "rctrl_renwnd32"
                and win32gui.GetWindowText(hwnd) == caption):
            found.append(hwnd)
    win32gui.EnumWindows(visit, None)
    return found[0] if found else None


def _add_teams(raw):
    """Press the Teams add-in's button on the open item and wait for the link.
    Returns a short note for the answer."""
    import subprocess
    import time
    if has_teams(raw):
        return "already there (Outlook adds Teams to new meetings here)"
    try:
        hwnd = _inspector_hwnd(raw)
    except Exception as e:
        return f"not added: could not find the meeting window ({e})"
    if not hwnd:
        return "not added: could not find the meeting window"
    try:
        run = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command",
             _TEAMS_PS % hwnd],
            capture_output=True, text=True, timeout=40,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        said = (run.stdout or "").strip().splitlines()
        said = said[-1] if said else (run.stderr or "").strip()[:200]
    except Exception as e:
        return f"not added: could not press the Teams button ({e})"
    if not said.startswith("invoked"):
        return ("not added: no Teams meeting button on this item's ribbon "
                f"({said or 'no answer'}) — is the Teams add-in enabled?")
    deadline = time.time() + _TEAMS_WAIT_SECONDS
    while time.time() < deadline:
        time.sleep(0.5)
        try:
            import pythoncom
            pythoncom.PumpWaitingMessages()
        except Exception:
            pass
        if has_teams(raw):
            return "added by the Teams add-in"
    return ("button pressed, but no join link appeared within "
            f"{_TEAMS_WAIT_SECONDS}s — check the open item")


# ------------------------------------------------------------- scheduling ---
#
# Free/busy comes from Exchange through Recipient.FreeBusy / AddressEntry.
# GetFreeBusy, which anyone may read for a colleague — the same data the
# Scheduling Assistant shows. Measured here: the string starts at MIDNIGHT of
# the given date (whatever its time of day), one character per interval, about
# 29 days long; 0 free, 1 tentative, 2 busy, 3 out of office, 4 working
# elsewhere. The date is passed at noon through com_date, so neither the UTC
# shift nor a DST edge can move it to the previous day.
#
# Colleagues' working hours are NOT readable over COM (their calendar's
# settings item is refused without delegate rights; measured). The user's own
# are (IPM.Configuration.WorkHours), and they are the default window.

FB_STATUS = {"0": "free", "1": "tentative", "2": "busy",
             "3": "out_of_office", "4": "working_elsewhere"}
_FB_RANK = {"0": 0, "4": 1, "1": 2, "2": 3, "3": 4}   # worst one wins in a slot
_ROOM_CAPACITY = "http://schemas.microsoft.com/mapi/proptag/0x08070003"
_DISPLAY_TYPE_EX = "http://schemas.microsoft.com/mapi/proptag/0x39050003"
_ROAMING_XML = "http://schemas.microsoft.com/mapi/proptag/0x7C080102"
_DAYS = ["monday", "tuesday", "wednesday", "thursday", "friday",
         "saturday", "sunday"]
DEFAULT_HOURS = {"start": "08:00", "end": "16:30", "days": [0, 1, 2, 3, 4]}
_MAX_DAYS = 28


def _parse_workhours(xml):
    """The user's working hours from Outlook's WorkHours XML, or None."""
    if isinstance(xml, (bytes, bytearray, memoryview)):
        xml = bytes(xml).decode("utf-8", "replace")
    start = re.search(r"<Start>(\d{1,2}:\d{2})", xml or "")
    end = re.search(r"<End>(\d{1,2}:\d{2})", xml or "")
    days = re.search(r"<WorkDays>([^<]*)</WorkDays>", xml or "")
    if not (start and end):
        return None
    names = (days.group(1).lower().split() if days else [])
    day_idx = [i for i, d in enumerate(_DAYS) if d in names] or DEFAULT_HOURS["days"]
    return {"start": start.group(1).zfill(5), "end": end.group(1).zfill(5),
            "days": day_idx}


def working_hours():
    """The user's own working hours as set in Outlook (start, end, workdays
    0=Monday). Colleagues' are not readable over COM; this is the window
    find_meeting_times assumes for everyone unless told otherwise."""
    try:
        cal = _raw_folder("calendar")
        storage = cal.GetStorage("IPM.Configuration.WorkHours", 2)  # by class
        parsed = _parse_workhours(storage.PropertyAccessor.GetProperty(_ROAMING_XML))
        if parsed:
            return {**parsed, "source": "your Outlook working hours"}
    except Exception:
        pass
    return {**DEFAULT_HOURS, "source": "default (yours could not be read)"}


def _hours(hours):
    if hours is None:
        return working_hours()
    if isinstance(hours, dict):
        return {**DEFAULT_HOURS, "source": "given", **hours}
    start, end = hours[0], hours[1]
    return {**DEFAULT_HOURS, "start": start, "end": end, "source": "given"}


def _minutes(hhmm):
    h, m = str(hhmm).split(":")[:2]
    return int(h) * 60 + int(m)


def _day0(value):
    """The midnight a window starts from."""
    return _dt.datetime(value.year, value.month, value.day)


def _when(value, default):
    if value is None:
        return default
    if isinstance(value, str):
        value = _dt.datetime.fromisoformat(value)
    elif isinstance(value, _dt.date) and not isinstance(value, _dt.datetime):
        value = _dt.datetime(value.year, value.month, value.day)
    return value.replace(tzinfo=None)


def _fb_blocks(fb, day0, interval, start, end):
    """Merged non-free stretches of a free/busy string within [start, end)."""
    out = []
    first = max(0, int((start - day0).total_seconds() // 60 // interval))
    last = min(len(fb), -(-int((end - day0).total_seconds() // 60) // interval))
    i = first
    while i < last:
        code = fb[i]
        j = i
        while j < last and fb[j] == code:
            j += 1
        if code != "0":
            out.append({"start": _iso(day0 + _dt.timedelta(minutes=i * interval)),
                        "end": _iso(day0 + _dt.timedelta(minutes=j * interval)),
                        "status": FB_STATUS.get(code, code)})
        i = j
    return out


def _fb_worst(fb, day0, interval, start, end):
    """The worst status code in [start, end); '?' past the string's end."""
    a = int((start - day0).total_seconds() // 60 // interval)
    b = -(-int((end - day0).total_seconds() // 60) // interval)
    if a < 0 or b > len(fb):
        return "?"
    chars = fb[a:b] or "0"
    return max(chars, key=lambda c: _FB_RANK.get(c, 5))


def _resolve_raw(name):
    """(row, raw recipient) for a name or address; row has resolved False
    when the address book has no single match (two Smiths: ask the user)."""
    ns = _raw_ns()
    recipient = ns.CreateRecipient(str(name))
    ok = False
    try:
        ok = bool(recipient.Resolve())
    except Exception:
        pass
    row = {"query": str(name), "resolved": ok}
    if ok:
        entry = recipient.AddressEntry
        row["name"] = entry.Name
        email = None
        try:
            user = entry.GetExchangeUser()
            email = user.PrimarySmtpAddress if user is not None else None
        except Exception:
            pass
        row["email"] = email or entry.Address
    return row, recipient


def _free_busy_string(recipient_or_entry, day0, interval):
    when = office.com_date(day0 + _dt.timedelta(hours=12))
    if hasattr(recipient_or_entry, "GetFreeBusy"):
        return recipient_or_entry.GetFreeBusy(when, interval, True)
    return recipient_or_entry.FreeBusy(when, interval, True)


def _people_fb(people, day0, interval, include_me):
    """Resolve everyone and fetch their free/busy. Returns (rows, unresolved);
    each row carries its string under "_fb" (None if Exchange gave none)."""
    rows, unresolved = [], []
    if include_me:
        me = _raw_ns().CurrentUser
        row = {"query": "me", "resolved": True, "name": me.Name, "me": True}
        try:
            user = me.AddressEntry.GetExchangeUser()
            row["email"] = user.PrimarySmtpAddress if user else me.Address
        except Exception:
            row["email"] = None
        entries = [(row, me.AddressEntry)]
    else:
        entries = []
    for person in _as_list(people):
        row, recipient = _resolve_raw(person)
        if not row["resolved"]:
            unresolved.append(row["query"])
            continue
        if any(r["email"] and r["email"] == row["email"] for r, _ in entries):
            continue
        entries.append((row, recipient))
    for row, source in entries:
        try:
            row["_fb"] = _free_busy_string(source, day0, interval)
        except Exception as e:
            row["_fb"] = None
            row["free_busy"] = f"unavailable ({e})"
        rows.append(row)
    return rows, unresolved


def _away_days(fb, day0, interval, start, end, hours):
    """Working days on which out-of-office covers at least half the hours."""
    out = []
    day = _day0(start)
    while day < end:
        if day.weekday() in hours["days"]:
            a = day + _dt.timedelta(minutes=_minutes(hours["start"]))
            b = day + _dt.timedelta(minutes=_minutes(hours["end"]))
            i = int((a - day0).total_seconds() // 60 // interval)
            j = int((b - day0).total_seconds() // 60 // interval)
            chunk = fb[max(i, 0):max(j, 0)]
            if chunk and chunk.count("3") * 2 >= len(chunk):
                out.append(day.date().isoformat())
        day += _dt.timedelta(days=1)
    return out


def free_busy(people, start=None, end=None, days=1, interval=15,
              include_me=False, hours=None):
    """Who is busy when: for each person (names or addresses), the busy,
    tentative, out-of-office and working-elsewhere stretches in the window,
    plus the working days they are away (out of office). Read-only; the same
    data Outlook's Scheduling Assistant shows. Names that do not resolve to
    exactly one person come back under `unresolved` — ask the user."""
    now = _dt.datetime.now().replace(second=0, microsecond=0)
    start = _when(start, _day0(now))
    end = _when(end, start + _dt.timedelta(days=days))
    if (end - start).days > _MAX_DAYS:
        raise OfficeError(f"window too long: free/busy covers about {_MAX_DAYS} days",
                          "ask for a shorter window, or two")
    hours = _hours(hours)
    day0 = _day0(start)
    rows, unresolved = _people_fb(people, day0, interval, include_me)
    for row in rows:
        fb = row.pop("_fb")
        if fb is None:
            continue
        row["blocks"] = _fb_blocks(fb, day0, interval, start, end)
        row["away_days"] = _away_days(fb, day0, interval, start, end, hours)
    return {"from": _iso(start), "to": _iso(end), "people": rows,
            "unresolved": unresolved, "working_hours": hours}


# ---------------------------------------------------------------- rooms ---

_ROOM_LISTS = ("all rooms", "összes helyiség", "minden helyiség")
_ROOM_CACHE = {"at": 0.0, "rows": None}
_ROOM_CACHE_SECONDS = 3600


def _room_entries():
    """Address entries of the meeting rooms: the "All Rooms" list, else every
    entry of the (offline) GAL whose display type is a room (DT_ROOM = 7).
    The online lists drop out whenever Outlook briefly loses Exchange
    ("temporarily lost contact"), measured here mid-session; the offline GAL
    scan still works then, it is only slower (~13 s for 360 entries)."""
    lists = _raw_ns().AddressLists
    for i in range(1, lists.Count + 1):
        al = lists.Item(i)
        if al.Name.lower() in _ROOM_LISTS:
            try:
                entries = al.AddressEntries
                return [entries.Item(k) for k in range(1, entries.Count + 1)]
            except Exception:
                break
    galleries = [lists.Item(i) for i in range(1, lists.Count + 1)
                 if "offline" in lists.Item(i).Name.lower()]
    try:
        galleries.append(_raw_ns().GetGlobalAddressList())
    except Exception:
        pass
    for gal in galleries:
        out = []
        try:
            entries = gal.AddressEntries
            for k in range(1, entries.Count + 1):
                entry = entries.Item(k)
                try:
                    if entry.PropertyAccessor.GetProperty(_DISPLAY_TYPE_EX) & 0xFF == 7:
                        out.append(entry)
                except Exception:
                    pass
        except Exception:
            continue
        if out:
            return out
    raise OfficeError("could not read the meeting rooms from the address book",
                      "Outlook may have lost its Exchange connection for a "
                      "moment; try again shortly")


def _all_rooms():
    """Every room as {name, email, capacity}, cached for an hour: rooms do not
    change mid-session, and the fallback scan is slow."""
    import time
    if _ROOM_CACHE["rows"] is None or time.time() - _ROOM_CACHE["at"] > _ROOM_CACHE_SECONDS:
        _ROOM_CACHE["rows"] = [_room_info(e) for e in _room_entries()]
        _ROOM_CACHE["at"] = time.time()
    return [dict(r) for r in _ROOM_CACHE["rows"]]


def _room_info(entry):
    row = {"name": entry.Name, "email": None, "capacity": None}
    try:
        user = entry.GetExchangeUser()
        row["email"] = user.PrimarySmtpAddress if user else entry.Address
    except Exception:
        row["email"] = getattr(entry, "Address", None)
    try:
        row["capacity"] = int(entry.PropertyAccessor.GetProperty(_ROOM_CAPACITY))
    except Exception:
        pass
    return row


def _rooms_raw(min_capacity=None, query=None):
    """Matching rooms, smallest that fits first, as (row, recipient) — the
    recipient is what free/busy is read from."""
    out = []
    for row in _all_rooms():
        if query and query.lower() not in (row["name"] + " " + (row["email"] or "")).lower():
            continue
        if min_capacity and (row["capacity"] is None or row["capacity"] < min_capacity):
            continue
        out.append(row)
    out.sort(key=lambda r: (r["capacity"] is None, r["capacity"] or 0, r["name"]))
    return [(row, _ResolveLater(row)) for row in out]


class _ResolveLater:
    """Free/busy source for a room row, resolved only when it is asked for."""

    def __init__(self, row):
        self.row = row

    def FreeBusy(self, when, interval, complete):
        _, recipient = _resolve_raw(self.row["email"] or self.row["name"])
        return recipient.FreeBusy(when, interval, complete)


def find_rooms(min_capacity=None, start=None, end=None, minutes=60,
               query=None, interval=15):
    """Meeting rooms from the address book with their capacity, smallest
    that fits first. With start (and end or minutes), each row also says
    whether the room is free then. Rooms with no capacity on record are left
    out when min_capacity is given."""
    rows = _rooms_raw(min_capacity, query)
    if start is None:
        return [row for row, _ in rows]
    start = _when(start, None)
    end = _when(end, start + _dt.timedelta(minutes=minutes))
    day0 = _day0(start)
    out = []
    for row, entry in rows:
        try:
            fb = _free_busy_string(entry, day0, interval)
            row["free"] = _fb_worst(fb, day0, interval, start, end) == "0"
        except Exception:
            row["free"] = None
        out.append(row)
    return out


def _room_row(room):
    """A find_rooms row for whatever was passed as room=."""
    if isinstance(room, dict):
        return room
    text = str(room).lower()
    for row, _ in _rooms_raw():
        if text in (row["email"] or "").lower() or text in row["name"].lower():
            return row
    row, _ = _resolve_raw(room)
    if not row["resolved"]:
        raise OfficeError(f"no meeting room matches {room!r}",
                          "find_rooms() lists them, with capacity")
    return {"name": row["name"], "email": row["email"], "capacity": None}


# ------------------------------------------------------- meeting times ---

def _round_up(value, step):
    minutes = value.hour * 60 + value.minute
    up = -(-minutes // step) * step
    return _day0(value) + _dt.timedelta(minutes=up)


def _spread(slots, limit):
    """Up to `limit` slots, taking one per day in turn so the options do not
    all fall on the first morning."""
    by_day = {}
    for s in slots:
        by_day.setdefault(s["start"][:10], []).append(s)
    days = sorted(by_day)
    out, rnd = [], 0
    while len(out) < limit and any(len(by_day[d]) > rnd for d in days):
        for d in days:
            if rnd < len(by_day[d]) and len(out) < limit:
                out.append(by_day[d][rnd])
        rnd += 1
    return sorted(out, key=lambda s: s["start"])


def find_meeting_times(people, minutes=60, start=None, days=5, end=None,
                       hours=None, step=30, include_me=True, room=None,
                       limit=6, interval=15):
    """Times when everyone is free, within working hours, for a meeting of
    `minutes`. Read-only: nothing is booked.

    people      names or addresses; the user is included unless include_me=False
    start/days  the window (default: from now, 5 days); end= instead of days
    hours       working hours: default the user's own from Outlook (colleagues'
                are not readable); ("09:00", "15:00") or a dict overrides
    room        True (room for everyone), a number (capacity) or None. Each
                slot then lists free rooms that fit, smallest first.

    Answer: `slots` — fully free ones first, spread over the days; if there
    are none, the least bad with each conflict named. `people` lists everyone
    resolved with their `away_days` (out of office); `unresolved` names that
    did not match exactly one person — ask the user, do not guess.
    """
    now = _dt.datetime.now().replace(second=0, microsecond=0)
    start = _when(start, now)
    end = _when(end, start + _dt.timedelta(days=days))
    if (end - start).days > _MAX_DAYS:
        raise OfficeError(f"window too long: free/busy covers about {_MAX_DAYS} days",
                          "search a shorter window")
    hours = _hours(hours)
    day0 = _day0(start)
    rows, unresolved = _people_fb(people, day0, interval, include_me)
    known = [r for r in rows if r.get("_fb")]

    capacity = None
    if room is True:
        capacity = len(rows) + len(unresolved)
    elif isinstance(room, int) and not isinstance(room, bool):
        capacity = room
    rooms = []
    if room:
        for row, entry in _rooms_raw(capacity):
            try:
                rooms.append((row, _free_busy_string(entry, day0, interval)))
            except Exception:
                pass

    candidates = []
    day = day0
    earliest = max(start, _round_up(now, step))
    while day < end:
        if day.weekday() in hours["days"]:
            t = day + _dt.timedelta(minutes=_minutes(hours["start"]))
            close = day + _dt.timedelta(minutes=_minutes(hours["end"]))
            while t + _dt.timedelta(minutes=minutes) <= close:
                t_end = t + _dt.timedelta(minutes=minutes)
                if t >= earliest and t_end <= end:
                    candidates.append(_score(t, t_end, known, rooms, day0,
                                             interval, bool(room)))
                t += _dt.timedelta(minutes=step)
        day += _dt.timedelta(days=1)

    free = [c for c in candidates if not c["conflicts"] and not c["tentative"]
            and (not room or c["rooms"])]
    if len(free) >= limit:
        chosen = _spread(free, limit)
        note = None
    else:
        free_ids = {id(c) for c in free}
        rest = [c for c in candidates if id(c) not in free_ids]
        rest.sort(key=lambda c: (len(c["conflicts"]), bool(room) and not c["rooms"],
                                 len(c["tentative"]), c["start"]))
        chosen = sorted(free, key=lambda c: c["start"]) + rest[:limit - len(free)]
        note = ("no time suits everyone in this window" if not free else
                f"only {len(free)} time(s) suit everyone; the rest have conflicts")
    for row in rows:
        fb = row.pop("_fb", None)
        if fb:
            row["away_days"] = _away_days(fb, day0, interval, start, end, hours)
    notes = [note] if note else []
    if unresolved:
        notes.append("some names did not resolve — their calendars are NOT "
                     "in this answer; ask the user who they meant")
    blind = [r.get("name") or r["query"] for r in rows if r.get("free_busy")]
    if blind:
        notes.append(f"no free/busy for {', '.join(blind)} — not checked")
    out = {"minutes": minutes, "from": _iso(start), "to": _iso(end),
           "working_hours": hours, "people": rows, "unresolved": unresolved,
           "slots": [_tidy(s) for s in chosen]}
    if room:
        out["room_capacity"] = capacity
        if not rooms:
            notes.append("no meeting room on record fits that many")
    if notes:
        out["note"] = "; ".join(notes)
    return out


def _score(t, t_end, people, rooms, day0, interval, want_room):
    slot = {"start": _iso(t), "end": _iso(t_end), "conflicts": [],
            "tentative": [], "remote": []}
    for row in people:
        code = _fb_worst(row["_fb"], day0, interval, t, t_end)
        who = row.get("name") or row["query"]
        if code in ("2", "3"):
            slot["conflicts"].append({"name": who, "status": FB_STATUS[code]})
        elif code == "1":
            slot["tentative"].append(who)
        elif code == "4":
            slot["remote"].append(who)
        elif code == "?":
            slot["conflicts"].append({"name": who, "status": "unknown"})
    if want_room:
        slot["rooms"] = [dict(r) for r, fb in rooms
                         if _fb_worst(fb, day0, interval, t, t_end) == "0"][:3]
    return slot


def _tidy(slot):
    """The slot as the answer shows it: empty lists left out."""
    return {k: v for k, v in slot.items()
            if not (k in ("tentative", "remote") and not v)}


# -------------------------------------------------------------- contacts ---

def resolve(name):
    """Look a person up in the address book (GAL included). Returns
    {"name", "email"} or None. For "send it to Smith" — resolve first."""
    recipient = _raw_ns().CreateRecipient(name)
    if not recipient.Resolve():
        return None
    entry = recipient.AddressEntry
    email = None
    try:
        user = entry.GetExchangeUser()
        if user is not None:
            email = user.PrimarySmtpAddress
    except Exception:
        pass
    return {"name": entry.Name, "email": email or entry.Address}


def find_contact(query, limit=10):
    """Search the user's Contacts folder, plus the address book."""
    q = _dasl_quote(query)
    items = _raw_folder("contacts").Items.Restrict(
        '@SQL=("urn:schemas:contacts:cn" LIKE \'%' + q + '%\' OR '
        '"urn:schemas:contacts:email1" LIKE \'%' + q + '%\' OR '
        '"urn:schemas:contacts:o" LIKE \'%' + q + '%\')')
    out, item = [], items.GetFirst()
    while item is not None and len(out) < limit:
        try:
            out.append({"name": item.FullName, "email": item.Email1Address,
                        "company": item.CompanyName,
                        "phone": item.BusinessTelephoneNumber or
                                 item.MobileTelephoneNumber,
                        "source": "contacts", "entry_id": item.EntryID})
        except Exception:
            pass
        item = items.GetNext()
    if len(out) < limit:
        hit = resolve(query)
        if hit and all(hit["email"] != c.get("email") for c in out):
            out.append({**hit, "source": "address book"})
    return out


def new_contact(full_name, email=None, company=None, phone=None, mobile=None,
                job_title=None, notes=None, display=True):
    raw = _raw_app().CreateItem(OL_CONTACT)
    raw.FullName = full_name
    for attr, value in (("Email1Address", email), ("CompanyName", company),
                        ("BusinessTelephoneNumber", phone),
                        ("MobileTelephoneNumber", mobile),
                        ("JobTitle", job_title), ("Body", notes)):
        if value:
            setattr(raw, attr, value)
    if display:
        raw.Display(False)
    return _Guarded(raw)


# ---------------------------------------------------------------- status ---

def outlook_status():
    """Is classic Outlook up, and the shape of the mailbox — counts only."""
    try:
        app = _raw_app()
    except OfficeError as e:
        return {"running": False, "note": str(e)}
    ns = app.GetNamespace("MAPI")
    inbox = ns.GetDefaultFolder(FOLDERS["inbox"])
    out = {"running": True, "version": app.Version,
           "accounts": [a.DisplayName for a in ns.Accounts],
           "inbox": {"items": inbox.Items.Count,
                     "unread": inbox.UnReadItemCount},
           "drafts": ns.GetDefaultFolder(FOLDERS["drafts"]).Items.Count}
    try:
        explorer = app.ActiveExplorer()
        out["selected"] = explorer.Selection.Count if explorer else 0
        out["item_window_open"] = app.ActiveInspector() is not None
    except Exception:
        pass
    return out
