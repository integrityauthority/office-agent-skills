# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Search and read Microsoft 365 content with the signed-in user's own rights.

Mail, calendar, OneDrive, SharePoint and Teams chats over Microsoft Graph,
using DELEGATED permissions: the user signs in through a normal browser
window and the agent sees exactly what that person can already see, nothing
more.

Every command prints exactly one JSON object and exits 0 on success, 1 on
failure — same contract as office.py:

    {"ok": true,  "data": ...}
    {"ok": false, "error": "...", "hint": "..."}

Design notes for whoever maintains this:

* An app registration of your own is REQUIRED (MSGRAPH_CLIENT_ID, and
  MSGRAPH_TENANT_ID for a single-tenant app). There is no borrowed default
  client: it would inherit whatever that app was consented to in the tenant.
* Reads are open, writes are CLOSED AT THE TRANSPORT. `graph()` refuses any
  non-GET call unless the USER enabled the write area in MSGRAPH_ALLOW_WRITE
  AND the caller names that area AND the decoded path matches the area's
  pattern AND the token actually holds the scope. The model can state an
  intent (`allow_write=`) but cannot grant itself the permission. Paths with
  dot segments or encoded slashes are refused outright, so a path cannot
  pass the check as one resource and reach the server as another.
  `POST /search/query` is whitelisted — it is the search API, it changes
  nothing.
* Scopes are granted INCREMENTALLY and remembered. Requesting the full read
  set on every silent call would fail for anyone who consented to a subset,
  so `login` records what consent actually returned and later calls ask for
  exactly that. Missing scope => a message naming the `login --add-scope`
  command to fix it, never a bare 403.
* The Search API's entityTypes cannot be freely mixed (mail, Teams messages,
  events and SharePoint items each want their own request). `search` splits
  the requested types into compatible groups, fans out, and merges. Callers
  should not have to know this.
* Search responses are enormous — one hit carries the whole resource. We
  compact per type down to the fields a human would read, and keep --raw for
  when that is not enough. This is the difference between a search that fits
  in a model's context and one that does not.
* A drive `/children` listing is compacted the same way: `count`, `folders`
  and `files`. Word and Excel bytes from `/content` become text here, as PDFs do.
* The token cache is OS-encrypted when the optional msal-extensions package
  is installed (DPAPI, macOS Keychain, libsecret). Without it: DPAPI on
  Windows when pywin32 is present, otherwise a plaintext file readable by the
  current user only (0600), with a warning on stderr.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import sys

GRAPH = "https://graph.microsoft.com/v1.0"
AUTHORITY = "https://login.microsoftonline.com/organizations"

# There is deliberately NO default client id. Borrowing someone else's public
# client (for example Microsoft's own Graph command line tools app) would
# inherit every permission already consented to that app in the tenant, Mail.Send
# included, and the sign-in log would name the wrong application. Each install
# registers its own public-client app and sets MSGRAPH_CLIENT_ID.
#
# TEMPORARY, opt-in only: MSGRAPH_CLIENT_ID=graph-cli signs in as Microsoft's
# Graph command line tools app, with the drawbacks above, for installs that
# have no registration of their own yet. Nothing selects it by default, and
# `status` warns while it is in use. It will be removed in a later version.
CLIENT_ID_ENV = "MSGRAPH_CLIENT_ID"
GRAPH_CLI_SWITCH = "graph-cli"
GRAPH_CLI_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
GRAPH_CLI_WARNING = (
    f"{CLIENT_ID_ENV}={GRAPH_CLI_SWITCH} borrows Microsoft's Graph command line "
    "tools app (temporary): it inherits every permission the tenant already "
    "consented to that app, and the sign-in log names that app. Register an "
    "app of your own and set its id instead.")
TENANT_ID_ENV = "MSGRAPH_TENANT_ID"
# Comma list of WRITE_AREAS the USER enabled. Empty (the default) = read-only.
ALLOW_WRITE_ENV = "MSGRAPH_ALLOW_WRITE"

RUNTIME_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                           "m365-graph")
CACHE_PATH = os.path.join(RUNTIME_DIR, "token-cache.bin")
# The msal-extensions cache, when that optional package is installed. Its own
# file: the format differs from ours.
EXT_CACHE_PATH = os.path.join(RUNTIME_DIR, "token-cache.msal-extensions.bin")
STATE_PATH = os.path.join(RUNTIME_DIR, "state.json")
# Where /content downloads are kept (unchanged location, so existing agent
# configurations that read from it keep working). Bounded by _prune_downloads.
DOWNLOAD_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                            "hermes", "cache", "m365")
_DOWNLOAD_KEEP_FILES = 50
_DOWNLOAD_KEEP_BYTES = 200 * 1024 * 1024

# Read scopes a normal user can consent to themselves in a default tenant.
# Deliberately excludes anything that always needs an administrator — notably
# ChannelMessage.Read.All (Teams *channel* posts). Chat.Read covers the 1:1
# and group chats the user is in, which is what "search Teams" usually means.
READ_SCOPES = [
    "User.Read",
    "Mail.Read",
    "Calendars.Read",
    "Files.Read.All",
    "Sites.Read.All",
    "Chat.Read",
    "People.Read",
]

# The smallest useful set — try this when the full set is refused, to find out
# whether consent is blocked outright or only for the broader scopes.
MINIMAL_SCOPES = ["User.Read", "Mail.Read"]

# Write areas. Each entry: path pattern the write may target, and the scope
# the token must hold. Adding an area here is a deliberate act; nothing is
# writable by default.
WRITE_AREAS = {
    "calendar": (re.compile(r"^/me/(events|calendars?/[^/]+/events)"),
                 "Calendars.ReadWrite"),
    "mail-send": (re.compile(r"^/me/(sendMail$|messages/[^/]+/(reply|replyAll|forward|send)$)"),
                  "Mail.Send"),
    "files": (re.compile(r"^/me/drive/"), "Files.ReadWrite.All"),
}

# Non-GET calls that change nothing. The search API is a POST because the
# query is a document, not because it writes.
SAFE_POSTS = (re.compile(r"^/search/query$"),)

# Search entityTypes that may travel in one request. Graph rejects most
# cross-group combinations, so we never build one.
SEARCH_GROUPS = [
    ["driveItem", "drive", "listItem", "list", "site"],   # OneDrive + SharePoint
    ["message"],                                          # Outlook mail
    ["chatMessage"],                                      # Teams chats
    ["event"],                                            # calendar
    ["person"],
]

# AADSTS codes worth translating. Everything else falls through with its own
# text, which Microsoft writes reasonably well.
AAD_HINTS = {
    "AADSTS65001": ("consent was not granted for these permissions",
                    "Run 'login --minimal' to see whether a smaller set is "
                    "allowed. If even that fails, user consent is disabled in "
                    "the tenant and an administrator has to approve the app."),
    "AADSTS90094": ("this permission needs administrator approval",
                    "Drop the scope that triggered it and retry — "
                    "'login --minimal' is the safe baseline. Teams CHANNEL "
                    "search (ChannelMessage.Read.All) always needs an admin."),
    "AADSTS700016": ("the application is not present in this tenant",
                     "Set MSGRAPH_CLIENT_ID to an app registered in your own "
                     "tenant, and MSGRAPH_TENANT_ID to that tenant's id."),
    "AADSTS50194": ("the app is registered single-tenant, but sign-in went to "
                    "the shared /organizations endpoint",
                    "Set MSGRAPH_TENANT_ID to the Directory (tenant) ID from "
                    "the app registration, next to MSGRAPH_CLIENT_ID."),
    "AADSTS7000218": ("the app registration does not allow public client flows",
                      "In Entra: the app -> Authentication -> 'Allow public "
                      "client flows' = Yes. No client secret is needed."),
    "AADSTS50076": ("multi-factor authentication is required",
                    "Complete the MFA prompt in the browser window, then "
                    "retry. Do not retry without the user present."),
    "AADSTS530003": ("device compliance policy blocked the sign-in",
                     "Conditional Access requires a managed device. This "
                     "cannot be worked around from here — tell the user."),
    "AADSTS50105": ("the user is not assigned to this application",
                    "An administrator restricted who may use the app."),
}


class GraphError(RuntimeError):
    """Raised by the library API; the CLI turns it into a JSON error object."""

    def __init__(self, message, hint=""):
        super().__init__(message)
        self.hint = hint


def _utf8_stdout():
    """Force UTF-8 on stdout.

    Python on Windows writes stdout in the console codepage (often a legacy
    one such as cp1252): an em-dash in a hint comes out as '?', and an
    accented letter in a document title raises UnicodeEncodeError mid-print, so the caller gets
    half a JSON object and a traceback.
    """
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def out(data):
    _utf8_stdout()
    print(json.dumps({"ok": True, "data": data}, ensure_ascii=False, default=str))
    sys.exit(0)


def fail(error, hint=""):
    _utf8_stdout()
    print(json.dumps({"ok": False, "error": str(error), "hint": hint},
                     ensure_ascii=False))
    sys.exit(1)


# -------------------------------------------------------------------- auth ---

def _msal():
    try:
        import msal
        return msal
    except ImportError:
        raise GraphError(
            "the msal package is not installed",
            "Install it into the Python your agent runs this with: "
            "'python -m pip install msal requests'.")


def registration_guide():
    """How to create the app registration this module needs. One paragraph,
    shown whenever MSGRAPH_CLIENT_ID is missing."""
    writes = sorted({scope for _, scope in WRITE_AREAS.values()})
    return (
        "Register your own app in Microsoft Entra ID (portal.azure.com -> "
        "Microsoft Entra ID -> App registrations -> New registration): "
        "supported account types 'this organizational directory only'; "
        "Authentication -> Add a platform -> 'Mobile and desktop applications' "
        "with redirect URI http://localhost; 'Allow public client flows' = Yes "
        "(no client secret). API permissions -> Microsoft Graph -> Delegated, "
        f"only: {', '.join(READ_SCOPES)}. Add {', '.join(writes)} only if you "
        f"will enable a write area with {ALLOW_WRITE_ENV}. Then set "
        f"{CLIENT_ID_ENV} to the Application (client) ID and {TENANT_ID_ENV} "
        "to the Directory (tenant) ID from the app's Overview page.")


def _configured_client_id():
    return os.environ.get(CLIENT_ID_ENV, "").strip()


def using_graph_cli():
    """True while the temporary graph-cli switch is on."""
    return _configured_client_id().lower() == GRAPH_CLI_SWITCH


def client_id():
    """The app registration to sign in with. Required, no default; the
    graph-cli switch is the only, temporary, opt-in exception."""
    cid = _configured_client_id()
    if not cid:
        raise GraphError(f"{CLIENT_ID_ENV} is not set: Microsoft Graph needs "
                         "an app registration of your own",
                         registration_guide())
    if cid.lower() == GRAPH_CLI_SWITCH:
        return GRAPH_CLI_CLIENT_ID
    return cid


def authority():
    """Where to sign in. Tenant-specific when MSGRAPH_TENANT_ID is set.

    /organizations works for a multi-tenant app, but NOT for an app registered
    as single-tenant ("accounts in this organizational directory only") —
    Entra refuses that with AADSTS50194. Single-tenant is the recommended
    registration, so the tenant id should travel with the client id.
    """
    tenant = os.environ.get(TENANT_ID_ENV, "").strip()
    return f"https://login.microsoftonline.com/{tenant}" if tenant else AUTHORITY


def _write_private(path, data):
    """Write bytes readable by the current user only (0600 on POSIX).

    os.open's mode applies only when the file is created, so an existing file
    is chmod-ed as well. On Windows the mode bits mean little; the file lives
    in the user's own %LOCALAPPDATA%, which other users cannot read.
    """
    os.makedirs(os.path.dirname(path), exist_ok=True)
    flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC | getattr(os, "O_BINARY", 0)
    fd = os.open(path, flags, 0o600)
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass
    with os.fdopen(fd, "wb") as fh:
        fh.write(data)


def _dpapi(data, unprotect=False):
    """Encrypt/decrypt with the current Windows user's DPAPI key.

    Returns (bytes, encrypted?). Without pywin32 (or off Windows) the data
    passes through unchanged and encrypted? is False.
    """
    try:
        import win32crypt
    except ImportError:
        return data, False
    if unprotect:
        return win32crypt.CryptUnprotectData(data, None, None, None, 0)[1], True
    return win32crypt.CryptProtectData(data, "m365-graph token cache",
                                       None, None, None, 0), True


_plaintext_warned = False


def _warn_plaintext_cache():
    """Once per process, on stderr (stdout carries the JSON answer)."""
    global _plaintext_warned
    if _plaintext_warned or sys.platform == "win32":
        return
    _plaintext_warned = True
    print(f"warning: the Microsoft Graph token cache at {CACHE_PATH} is stored "
          "unencrypted (readable by this user only). Install msal-extensions "
          "for an OS-encrypted cache (Keychain, libsecret).", file=sys.stderr)


def _persisted_cache():
    """An OS-encrypted cache from msal-extensions, or None when unavailable.

    msal-extensions is optional: it picks DPAPI on Windows, the Keychain on
    macOS and libsecret on Linux. It raises when the platform store is missing
    (no libsecret, no D-Bus session), and then we fall back to our own file.
    """
    try:
        import msal_extensions
    except ImportError:
        return None
    try:
        persistence = msal_extensions.build_encrypted_persistence(EXT_CACHE_PATH)
        return msal_extensions.PersistedTokenCache(persistence)
    except Exception:
        return None


def _load_cache():
    persisted = _persisted_cache()
    if persisted is not None:
        # It reads and writes the store itself on every change.
        persisted._m365_persisted = True
        return persisted
    msal = _msal()
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_PATH):
        try:
            # Tighten a cache an older version wrote with default permissions.
            os.chmod(CACHE_PATH, 0o600)
        except OSError:
            pass
        try:
            with open(CACHE_PATH, "rb") as fh:
                cache.deserialize(_dpapi(fh.read(), unprotect=True)[0].decode("utf-8"))
        except Exception:
            # A cache from another user, another machine, or a rotated DPAPI
            # key is unreadable, not corrupt-and-fatal: sign in again.
            pass
    return cache


def _save_cache(cache):
    if getattr(cache, "_m365_persisted", False) or not cache.has_state_changed:
        return
    blob, encrypted = _dpapi(cache.serialize().encode("utf-8"))
    if not encrypted:
        _warn_plaintext_cache()
    _write_private(CACHE_PATH, blob)


def _state():
    try:
        with open(STATE_PATH, encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def _save_state(**kw):
    st = _state()
    st.update(kw)
    # Account name and scopes: not a secret, but nobody else's business.
    _write_private(STATE_PATH, json.dumps(st, ensure_ascii=False, indent=2)
                   .encode("utf-8"))


def granted_scopes():
    """Scopes consent actually returned at the last sign-in."""
    return _state().get("granted_scopes", [])


def _app(cache):
    msal = _msal()
    return msal.PublicClientApplication(client_id(), authority=authority(),
                                        token_cache=cache)


def _aad_error(result):
    desc = result.get("error_description") or result.get("error") or "sign-in failed"
    for code, (msg, hint) in AAD_HINTS.items():
        if code in desc:
            return GraphError(f"{msg} ({code})", hint)
    first = desc.strip().splitlines()[0][:400]
    return GraphError(f"sign-in failed: {first}",
                      "Read the message above — Microsoft usually names the "
                      "exact policy or permission at fault.")


def login(scopes=None, interactive=True):
    """Acquire a token, opening a browser window only when necessary."""
    scopes = list(scopes or granted_scopes() or READ_SCOPES)
    cache = _load_cache()
    app = _app(cache)
    result = None

    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(scopes, account=accounts[0])

    if not result:
        if not interactive:
            raise GraphError(
                "no usable token for the requested scopes",
                "Someone has to sign in interactively first. Ask the user to "
                "run the login step; a browser window will open.")
        result = app.acquire_token_interactive(
            scopes=scopes,
            prompt="select_account" if not accounts else None,
        )

    if "access_token" not in result:
        _save_cache(cache)
        raise _aad_error(result)

    _save_cache(cache)
    got = (result.get("scope") or "").split()
    # Keep the union: consent is incremental, so a later --add-scope must not
    # make us forget what we already hold.
    merged = sorted(set(granted_scopes()) | set(s for s in got
                                                if not s.startswith("openid")
                                                and s not in ("profile", "email",
                                                              "offline_access")))
    account = (result.get("id_token_claims") or {})
    _save_state(granted_scopes=merged,
                account=account.get("preferred_username") or
                        (accounts[0]["username"] if accounts else None),
                tenant=account.get("tid"),
                client_id=client_id())
    return result["access_token"], merged


def _token(need_scope=None):
    """Silent token for the scopes we already hold. Never opens a browser."""
    have = granted_scopes()
    if not have:
        raise GraphError(
            "not signed in to Microsoft 365",
            "Run the login command first: it opens a browser window where the "
            "user signs in with their work account. Nothing is cached until "
            "they do.")
    if need_scope and need_scope not in have:
        raise GraphError(
            f"the current token does not include {need_scope}",
            f"Ask the user to approve it: "
            f"'microsoft_graph.py login --add-scope {need_scope}'. That opens "
            f"a consent window; it is their decision, not yours to assume.")
    token, _ = login(scopes=have, interactive=False)
    return token


# -------------------------------------------------------------------- http ---

_MAX_FILE_BYTES = 30 * 1024 * 1024
_TEXT_LIMIT = 60_000
_OCR_MAX_PAGES = 15


def _env(name, default=""):
    return (os.environ.get(name) or default).strip()


def _read_pdf(data, limit=_TEXT_LIMIT, ocr="auto"):
    """The first pages of a PDF, read by shared/pdfread.py -- the same module
    and the same order as file-reader: text layer, then Windows OCR on this
    machine (auto), your OCR server (ocr="server"), and the cloud model only
    with ocr="cloud", after the user agreed.

    Returns (text, text_source, note, cloud_offer, ocr_upgrade).
    """
    here = os.path.dirname(os.path.abspath(__file__))
    if here not in sys.path:  # imported from elsewhere, e.g. execute_code
        sys.path.insert(0, here)
    import pdfread

    notes = []
    try:
        count = pdfread.page_count(data)
        if count > _OCR_MAX_PAGES:
            notes.append(f"Read the first {_OCR_MAX_PAGES} of {count} pages.")
        r = pdfread.read_pages(data, pages=list(range(min(count, _OCR_MAX_PAGES))),
                               ocr=ocr, ocr_limit=_OCR_MAX_PAGES)
    except pdfread.PdfError as exc:
        return "", "", f"{exc}. {exc.hint}".strip(), None, None
    sources, parts = [], []
    for index in r["selected"]:
        label = r["sources"][index]
        if label:
            parts.append(f"--- page {index + 1} ---\n{r['texts'][index]}")
            if label not in sources:
                sources.append(label)
    notes += r["notes"]
    text = "\n\n".join(parts).strip()[:limit]
    if not text and not notes and not r["cloud_offer"]:
        notes.append("The file is saved locally and no layer returned text.")
    return text, "+".join(sources), " ".join(notes), r["cloud_offer"], r["ocr_upgrade"]


def _compact_children(path, payload):
    """A drive listing down to names the model can repeat without counting."""
    items = payload.get("value") if isinstance(payload, dict) else None
    if not isinstance(items, list):
        return payload
    if any(not isinstance(item, dict) or "name" not in item for item in items):
        return payload
    folders, files = [], []
    for item in items:
        row = {"name": item.get("name") or "", "id": item.get("id") or ""}
        folder = item.get("folder")
        if isinstance(folder, dict):
            child = folder.get("childCount")
            if isinstance(child, int):
                row["child_count"] = child
            folders.append({k: v for k, v in row.items() if v != ""})
        else:
            size = item.get("size")
            if isinstance(size, int):
                row["size"] = size
            files.append({k: v for k, v in row.items() if v != ""})
    out = {
        "path": path,
        "count": len(folders) + len(files),
        "folders": folders,
        "files": files,
    }
    if payload.get("@odata.nextLink") or payload.get("truncated_after_pages"):
        out["truncated"] = True
        out["note"] = (
            "Only the first page is here. Open one folder by id, "
            "or call again with a larger $top."
        )
    return out


def _present_graph(path, payload):
    if path.rstrip("/").endswith("/children"):
        return _compact_children(path, payload)
    return payload


def _office_kind(data, content_type):
    """pdf, docx, xlsx, ole (legacy .doc/.xls), or empty when unknown."""
    ct = (content_type or "").split(";")[0].strip().lower()
    if data.startswith(b"%PDF") or ct == "application/pdf":
        return "pdf"
    if "wordprocessingml" in ct:
        return "docx"
    if "spreadsheetml" in ct:
        return "xlsx"
    if data.startswith(b"PK\x03\x04"):
        import io
        import zipfile
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = zf.namelist()
        except Exception:
            return ""
        if any(name.startswith("word/") for name in names):
            return "docx"
        if any(name.startswith("xl/") for name in names):
            return "xlsx"
    if data.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "ole"
    return ""


def _read_docx(data, limit):
    import io
    from docx import Document

    doc = Document(io.BytesIO(data))
    parts = []
    for paragraph in doc.paragraphs:
        text = (paragraph.text or "").strip()
        if text:
            parts.append(text)
    for table in doc.tables:
        for row in table.rows:
            cells = [(cell.text or "").strip().replace("\n", " ") for cell in row.cells]
            line = "\t".join(cells).strip()
            if line:
                parts.append(line)
    return "\n".join(parts).strip()[:limit]


_XLSX_MAX_SHEETS = 10
_XLSX_MAX_ROWS = 40
_XLSX_MAX_COLS = 12


def _workbook_text(data, data_only):
    import io
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=data_only)
    try:
        parts = []
        clipped = False
        names = list(wb.sheetnames)
        if len(names) > _XLSX_MAX_SHEETS:
            clipped = True
            names = names[:_XLSX_MAX_SHEETS]
        for name in names:
            lines = []
            for index, row in enumerate(wb[name].iter_rows(values_only=True)):
                if index >= _XLSX_MAX_ROWS:
                    clipped = True
                    break
                if len(row) > _XLSX_MAX_COLS:
                    clipped = True
                cells = [
                    "" if cell is None else str(cell).replace("\n", " ").strip()
                    for cell in row[:_XLSX_MAX_COLS]
                ]
                if any(cells):
                    lines.append("\t".join(cells).rstrip())
            if lines:
                parts.append("# " + name + "\n" + "\n".join(lines))
        return "\n\n".join(parts).strip(), clipped, len(wb.sheetnames)
    finally:
        wb.close()


def _read_xlsx(data, limit):
    text, clipped, sheet_count = _workbook_text(data, True)
    notes = []
    if not text:
        text, clipped, sheet_count = _workbook_text(data, False)
        if text:
            notes.append("Cached cell values were empty, so formulas are shown.")
    if sheet_count > _XLSX_MAX_SHEETS:
        notes.append(f"{sheet_count - _XLSX_MAX_SHEETS} further sheet(s) omitted.")
    if clipped:
        notes.append(
            f"Each sheet is clipped to {_XLSX_MAX_ROWS} rows and {_XLSX_MAX_COLS} columns."
        )
    return text[:limit], " ".join(notes)


def _prune_downloads(keep=None):
    """Delete the oldest downloads beyond _DOWNLOAD_KEEP_FILES files or
    _DOWNLOAD_KEEP_BYTES bytes. The file just written (`keep`) always stays."""
    try:
        entries = []
        for name in os.listdir(DOWNLOAD_DIR):
            full = os.path.join(DOWNLOAD_DIR, name)
            if os.path.isfile(full):
                st = os.stat(full)
                entries.append((st.st_mtime, st.st_size, full))
    except OSError:
        return
    entries.sort(reverse=True)                 # newest first
    count = total = 0
    for _, size, full in entries:
        count += 1
        total += size
        if full == keep:
            continue
        if count > _DOWNLOAD_KEEP_FILES or total > _DOWNLOAD_KEEP_BYTES:
            try:
                os.remove(full)
            except OSError:
                pass


def _download_drive_content(path, timeout, ocr="auto"):
    """GET a drive item's /content.

    Graph answers with a redirect to a pre-authenticated SharePoint URL and
    the body is the file itself, not JSON. The bearer token must not be sent
    to that URL. Opening it in a browser fails: that session is not signed in.
    """
    import requests

    token = _token()
    url = GRAPH + path
    response = requests.get(
        url,
        headers={"Authorization": f"Bearer {token}"},
        allow_redirects=False,
        timeout=timeout,
    )
    if response.status_code in (301, 302, 303, 307, 308):
        location = response.headers.get("Location")
        if not location:
            raise GraphError("the content redirect had no Location header",
                             "Read the item metadata again and retry /content.")
        response = requests.get(location, timeout=timeout)
    if response.status_code == 401:
        raise GraphError("Microsoft Graph rejected the token (401)",
                         "The token expired or was revoked. Sign in again.")
    if response.status_code == 403:
        raise GraphError(
            f"Microsoft Graph denied the request (403): {response.text[:300]}",
            "The signed-in user cannot read this file.")
    if not response.ok:
        raise GraphError(f"HTTP {response.status_code}: {response.text[:400]}")
    data = response.content or b""
    if len(data) > _MAX_FILE_BYTES:
        raise GraphError(
            f"the file is {len(data)} bytes, above the {_MAX_FILE_BYTES} byte cap",
            "Read the metadata and ask the user for a smaller file.")

    content_type = response.headers.get("Content-Type", "").split(";")[0].strip()
    item = path[:-len("/content")].rstrip("/").rsplit("/", 1)[-1]
    item = re.sub(r"[^A-Za-z0-9._-]", "_", item)[:80] or "file"
    kind = _office_kind(data, content_type)
    ext = {"pdf": ".pdf", "docx": ".docx", "xlsx": ".xlsx", "ole": ".ole"}.get(kind, "")
    saved = os.path.join(DOWNLOAD_DIR, item + ext)
    # The user's own documents: readable by them only, and the folder is
    # pruned so it does not grow without bound.
    _write_private(saved, data)
    _prune_downloads(keep=saved)

    text = ""
    source = ""
    ocr_note = ""
    cloud_offer = ocr_upgrade = None
    if kind == "pdf":
        text, source, ocr_note, cloud_offer, ocr_upgrade = _read_pdf(data, ocr=ocr)
    elif kind == "docx":
        try:
            text = _read_docx(data, _TEXT_LIMIT)
            source = "docx"
        except Exception as exc:
            ocr_note = f"Word text could not be read ({type(exc).__name__})."
    elif kind == "xlsx":
        try:
            text, ocr_note = _read_xlsx(data, _TEXT_LIMIT)
            source = "xlsx"
        except Exception as exc:
            ocr_note = f"Excel text could not be read ({type(exc).__name__})."
    elif kind == "ole":
        ocr_note = (
            "This is a legacy Word or Excel file (.doc or .xls). "
            "Ask for the .docx or .xlsx copy, then call /content on that item."
        )
    result = {
        "saved_to": saved,
        "content_type": content_type or ("application/pdf" if kind == "pdf" else "application/octet-stream"),
        "size": len(data),
    }
    if text:
        result["text"] = text
        result["text_source"] = source
        result["truncated"] = len(text) >= _TEXT_LIMIT
        if ocr_note:
            result["note"] = ocr_note
    else:
        result["text"] = ""
        if source:
            result["text_source"] = source
        result["note"] = ocr_note or (
            "The file is saved. Its text was not extracted here. "
            "Word, Excel and PDF are the formats read from /content. "
            "Do not open a SharePoint or download URL in the browser, "
            "and do not call /preview."
        )
    if ocr_upgrade:
        result["ocr_upgrade"] = ocr_upgrade
    if cloud_offer:
        result["cloud_ocr_needs_approval"] = cloud_offer
    return result


def enabled_write_areas():
    """The write areas the USER turned on in MSGRAPH_ALLOW_WRITE.

    Default empty: read-only. Names that are not in WRITE_AREAS are ignored,
    so a typo enables nothing rather than something unexpected.
    """
    raw = os.environ.get(ALLOW_WRITE_ENV, "")
    names = {part.strip().lower() for part in raw.split(",")}
    return {name for name in names if name in WRITE_AREAS}


_ENCODED_SEPARATOR = re.compile(r"%(2f|5c)", re.I)


def _checked_path(path):
    """The path portion of `path`, percent-decoded, for the gates to match on.

    Refuses outright what would let the server resolve a different path than
    the one the write gate checked: dot segments ('.' or '..', raw or
    percent-encoded in any case, double-encoded too), encoded slashes or
    backslashes (%2f, %5c), raw backslashes, and control characters. No
    legitimate Graph path needs any of these.
    """
    from urllib.parse import unquote

    def refuse(why):
        raise GraphError(
            f"refused: the path {path[:200]!r} {why}",
            "Address the resource directly, without '.', '..', encoded "
            "slashes or backslashes. Use ids from a previous answer.")

    # The query string and fragment never take part in routing.
    raw = re.split(r"[?#]", path, maxsplit=1)[0]
    level = raw
    # Decode until stable, so %252e%252e (double-encoded) is seen as '..'.
    for _ in range(5):
        if _ENCODED_SEPARATOR.search(level):
            refuse("contains an encoded slash or backslash")
        decoded = unquote(level)
        if decoded == level:
            break
        level = decoded
    else:
        refuse("is encoded too many times")
    if "\\" in level:
        refuse("contains a backslash")
    if any(ord(ch) < 0x20 or ord(ch) == 0x7f for ch in level):
        refuse("contains a control character")
    if any(segment in (".", "..") for segment in level.split("/")):
        refuse("contains a '.' or '..' segment")
    return level


# Retry-After can be large (or hostile). Never sleep longer than this.
_RETRY_AFTER_CAP = 60.0


def _retry_after(value, default):
    """Seconds to wait from a Retry-After header, capped.

    The header is either delta-seconds ("120") or an HTTP-date
    ("Wed, 21 Oct 2026 07:28:00 GMT"). Anything unparseable falls back to
    `default`; a date in the past means no wait.
    """
    import email.utils

    seconds = default
    text = (value or "").strip()
    if text:
        try:
            seconds = float(text)
        except ValueError:
            try:
                when = email.utils.parsedate_to_datetime(text)
            except (TypeError, ValueError, IndexError):
                when = None
            if when is not None:
                if when.tzinfo is None:          # HTTP-dates are always GMT
                    when = when.replace(tzinfo=_dt.timezone.utc)
                now = _dt.datetime.now(_dt.timezone.utc)
                seconds = (when - now).total_seconds()
    if seconds != seconds:                       # NaN from float("nan")
        seconds = default
    return max(0.0, min(float(seconds), _RETRY_AFTER_CAP))


def graph(method, path, *, params=None, body=None, allow_write=None,
          headers=None, timeout=60, all_pages=False, page_cap=10, ocr="auto"):
    """Call Microsoft Graph. Reads are open; writes must be named explicitly.

    Import this from execute_code to go beyond the typed commands:

        import sys; sys.path.insert(0, r"<skill>/scripts")
        from microsoft_graph import graph
        graph("GET", "/me/messages", params={"$top": 5})

    Writes need `allow_write=<area>` from WRITE_AREAS, and the path has to
    belong to that area — otherwise the call is refused here, before any
    request goes out.
    """
    import requests

    method = method.upper()
    path = "/" + (path or "").lstrip("/")
    # Every gate below matches on the DECODED path, and tricks that would let
    # the server resolve a different path than the one checked are refused.
    checked = _checked_path(path)
    need = None
    if method == "GET" and path == "/":
        raise GraphError(
            "refused: a Graph path is required",
            "An empty path returns the API catalogue, not the user's files. "
            "The signed-in user's OneDrive root is /me/drive/root/children. "
            "A folder from that list is /me/drive/items/<id>/children. "
            "A Word, Excel or PDF file is /me/drive/items/<id>/content.")
    if method == "GET" and path.rstrip("/").endswith("/children"):
        params = dict(params or {})
        if not any(str(key).lower() == "$select" for key in params):
            params["$select"] = "id,name,size,folder,file"
        if not any(str(key).lower() == "$top" for key in params):
            params["$top"] = "50"
    if method == "GET" and path.rstrip("/").endswith("/content"):
        return _download_drive_content(path, timeout, ocr=ocr)

    if method != "GET":
        if checked == "/$batch":
            inner = ((body or {}).get("requests") or [])
            bad = [r.get("method", "?") for r in inner
                   if str(r.get("method", "")).upper() != "GET"]
            if bad:
                raise GraphError(
                    f"refused: $batch may only carry GET sub-requests (found {bad})",
                    "Batching is for fanning out reads. Send writes one by "
                    "one through the area they belong to.")
        elif method == "POST" and any(p.match(checked) for p in SAFE_POSTS):
            pass
        elif allow_write is None:
            raise GraphError(
                f"refused: {method} {path} is a write and no area was allowed",
                "This helper is read-only unless the caller passes "
                f"allow_write=<area>, one of {sorted(WRITE_AREAS)}, and the "
                f"user enabled that area in {ALLOW_WRITE_ENV}. Tell the user "
                "what you intend to change and let them confirm first.")
        else:
            if allow_write not in WRITE_AREAS:
                raise GraphError(f"unknown write area {allow_write!r}",
                                 f"known areas: {sorted(WRITE_AREAS)}")
            # allow_write is only the caller's stated intent, and the caller
            # may be the model. The user's own setting decides.
            if allow_write not in enabled_write_areas():
                raise GraphError(
                    f"refused: the {allow_write!r} write area is not enabled",
                    f"Writes are off unless the user turns them on. To allow "
                    f"this one, the user sets the environment variable "
                    f"{ALLOW_WRITE_ENV}={allow_write} (a comma list of "
                    f"{sorted(WRITE_AREAS)}) and restarts the agent. Do not "
                    "set it yourself.")
            pattern, need = WRITE_AREAS[allow_write]
            if not pattern.match(checked):
                raise GraphError(
                    f"refused: {path} is outside the {allow_write!r} area",
                    f"{allow_write!r} only covers paths matching "
                    f"{pattern.pattern}. Pick the right area rather than a "
                    "wider one.")

    token = _token(need_scope=need)
    hdrs = {"Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
            "Accept": "application/json"}
    hdrs.update(headers or {})

    # `path` always starts with "/" (normalised above), so it is always
    # relative to GRAPH: a caller cannot point the bearer token elsewhere.
    url = GRAPH + path
    collected, pages = None, 0

    while True:
        for attempt in (1, 2, 3):
            r = requests.request(method, url, headers=hdrs, params=params,
                                 json=body, timeout=timeout)
            if (r.status_code == 429 or r.status_code >= 500) and attempt < 3:
                import time
                time.sleep(_retry_after(r.headers.get("Retry-After"), 2 * attempt))
                continue
            break

        if r.status_code == 401:
            raise GraphError("Microsoft Graph rejected the token (401)",
                             "The token expired or was revoked. Sign in again "
                             "with the login command.")
        if r.status_code == 403:
            raise GraphError(
                f"Microsoft Graph denied the request (403): {r.text[:300]}",
                "Either the token lacks the scope for this path, or the user "
                "genuinely has no access to that mailbox/site. Check "
                "'scopes' before assuming it is a permission bug.")
        if r.status_code == 404:
            raise GraphError(f"not found: {path}",
                             "Check the id or path. A deleted item and a "
                             "mistyped id look the same from here.")
        if not r.ok:
            raise GraphError(f"HTTP {r.status_code}: {r.text[:400]}")

        payload = r.json() if r.content else {}
        params = None                          # nextLink carries its own query

        if not all_pages:
            return _present_graph(path, payload)
        if collected is None:
            collected = payload
        else:
            collected.setdefault("value", []).extend(payload.get("value", []))
        pages += 1
        url = payload.get("@odata.nextLink")
        if url and not str(url).startswith(GRAPH + "/"):
            # The token goes with every page; follow only links back to Graph.
            url = None
        if not url or pages >= page_cap:
            if url:
                collected["truncated_after_pages"] = pages
            collected.pop("@odata.nextLink", None)
            return _present_graph(path, collected)


# ------------------------------------------------------------------ search ---

def _text(html, limit=600):
    """Crude HTML to text. Good enough for previews, never for reproduction."""
    if not html:
        return ""
    s = re.sub(r"(?is)<(script|style).*?</\1>", " ", html)
    s = re.sub(r"(?s)<[^>]+>", " ", s)
    s = (s.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<")
          .replace("&gt;", ">").replace("&quot;", '"').replace("&#39;", "'"))
    return re.sub(r"\s+", " ", s).strip()[:limit]


def _compact(hit):
    """One search hit down to the fields a person would actually read."""
    res = hit.get("resource") or {}
    kind = (res.get("@odata.type") or "").rsplit(".", 1)[-1]
    rec = {"type": kind or "unknown", "rank": hit.get("rank")}
    summary = _text(hit.get("summary"), 300)

    if kind == "message":
        frm = ((res.get("from") or {}).get("emailAddress") or {})
        rec.update(subject=res.get("subject"),
                   sender=frm.get("address") or frm.get("name"),
                   received=res.get("receivedDateTime"),
                   has_attachments=res.get("hasAttachments"),
                   preview=summary or _text((res.get("body") or {}).get("content"), 300),
                   id=res.get("id"), link=res.get("webLink"))
    elif kind in ("driveItem", "listItem", "drive", "list", "site"):
        parent = (res.get("parentReference") or {})
        rec.update(name=res.get("name") or res.get("displayName"),
                   modified=res.get("lastModifiedDateTime"),
                   size=res.get("size"),
                   location=parent.get("path") or parent.get("siteId"),
                   preview=summary,
                   id=res.get("id"), link=res.get("webUrl"))
    elif kind == "chatMessage":
        frm = ((res.get("from") or {}).get("user") or {})
        rec.update(sender=frm.get("displayName"),
                   created=res.get("createdDateTime"),
                   preview=summary or _text((res.get("body") or {}).get("content"), 300),
                   chat_id=res.get("chatId"), id=res.get("id"),
                   link=res.get("webUrl"))
    elif kind == "event":
        rec.update(subject=res.get("subject"),
                   start=(res.get("start") or {}).get("dateTime"),
                   organizer=(((res.get("organizer") or {}).get("emailAddress")
                               or {}).get("address")),
                   preview=summary, id=res.get("id"), link=res.get("webLink"))
    else:
        rec.update(name=res.get("displayName") or res.get("name"),
                   preview=summary, id=res.get("id"))
    return {k: v for k, v in rec.items() if v not in (None, "", [])}


def search(query, types=None, top=15, start=0, raw=False):
    """Search across Microsoft 365. Types that Graph refuses to mix are fanned out."""
    wanted = [t.strip() for t in (types or ["message", "driveItem", "chatMessage"])
              if t.strip()]
    known = {t for g in SEARCH_GROUPS for t in g}
    unknown = [t for t in wanted if t not in known]
    if unknown:
        raise GraphError(f"unknown entityTypes: {unknown}",
                         f"pick from {sorted(known)}")

    # Fail fast on auth. Without this the per-group handler below turns one
    # "nobody signed in" into three identical failures wrapped in a hint about
    # SharePoint scopes, which sends the reader looking in the wrong place.
    _token()

    results, errors = [], {}
    for group in SEARCH_GROUPS:
        ask = [t for t in wanted if t in group]
        if not ask:
            continue
        body = {"requests": [{"entityTypes": ask,
                              "query": {"queryString": query},
                              "from": start, "size": top}]}
        try:
            payload = graph("POST", "/search/query", body=body)
        except GraphError as e:
            # One group failing (usually a missing scope) must not sink the
            # rest of the search — report it alongside what did work.
            errors[",".join(ask)] = str(e)
            continue
        for value in payload.get("value", []):
            for container in value.get("hitsContainers", []):
                for hit in container.get("hits", []):
                    results.append(hit if raw else _compact(hit))

    if not results and errors and len(errors) == len([
            g for g in SEARCH_GROUPS if any(t in wanted for t in g)]):
        raise GraphError("every part of the search failed: "
                         + json.dumps(errors, ensure_ascii=False),
                         "Check 'scopes' — SharePoint/OneDrive needs "
                         "Sites.Read.All, Teams chats need Chat.Read.")

    if not raw:
        results.sort(key=lambda r: (r.get("rank") or 999))
    return {"query": query, "types": wanted, "count": len(results),
            "hits": results, **({"partial_failures": errors} if errors else {})}


# -------------------------------------------------------------- commands ----

def cmd_status(a):
    st = _state()
    report = {
        "msal_installed": True,
        "client_id": _configured_client_id() or None,
        "authority": authority(),
        "signed_in": False,
        "account": st.get("account"),
        "granted_scopes": granted_scopes(),
        "write_areas_enabled": sorted(enabled_write_areas()),
        "cache": next((p for p in (EXT_CACHE_PATH, CACHE_PATH)
                       if os.path.exists(p)), None),
    }
    try:
        _msal()
    except GraphError as e:
        report["msal_installed"] = False
        report["hint"] = e.hint
        out(report)
    if not report["client_id"]:
        report["error"] = f"{CLIENT_ID_ENV} is not set"
        report["hint"] = registration_guide()
        out(report)
    if using_graph_cli():
        report["warning"] = GRAPH_CLI_WARNING
    if granted_scopes():
        try:
            me = graph("GET", "/me", params={
                "$select": "displayName,userPrincipalName,mail"})
            report["signed_in"] = True
            report["me"] = me
        except GraphError as e:
            report["token_error"] = str(e)
            report["hint"] = e.hint
    else:
        report["hint"] = ("Nobody has signed in yet. Run the login command — "
                          "a browser window opens for the user.")
    out(report)


def cmd_login(a):
    scopes = MINIMAL_SCOPES if a.minimal else list(READ_SCOPES)
    scopes = sorted(set(scopes) | set(granted_scopes()) | set(a.add_scope or []))
    _, merged = login(scopes=scopes, interactive=True)
    me = graph("GET", "/me", params={"$select": "displayName,userPrincipalName"})
    _save_state(account=me.get("userPrincipalName"))
    out({"signed_in_as": me.get("userPrincipalName"),
         "display_name": me.get("displayName"),
         "granted_scopes": merged,
         "note": "Token cached for this user only. "
                 "Later runs are silent until it is revoked or expires."})


def cmd_logout(a):
    removed = []
    for path in (CACHE_PATH, EXT_CACHE_PATH, STATE_PATH):
        try:
            os.remove(path)
            removed.append(path)
        except FileNotFoundError:
            pass
    out({"removed": removed,
         "note": "Local token cache cleared. The Entra-side consent still "
                 "stands — revoke that in the account's app permissions."})


def cmd_scopes(a):
    have = set(granted_scopes())
    out({"granted": sorted(have),
         "read_set_missing": [s for s in READ_SCOPES if s not in have],
         "write_areas": {k: {"scope": v[1], "paths": v[0].pattern,
                             "granted": v[1] in have,
                             "enabled_by_user": k in enabled_write_areas()}
                         for k, v in WRITE_AREAS.items()},
         "note": "Add one with: login --add-scope <Scope>. Teams CHANNEL "
                 "messages (ChannelMessage.Read.All) always need an admin."})


def cmd_whoami(a):
    out(graph("GET", "/me"))


def cmd_search(a):
    out(search(a.query, types=(a.types or "").split(",") if a.types else None,
               top=a.top, start=a.start, raw=a.raw))


def cmd_mail_list(a):
    folder = f"/me/mailFolders/{a.folder}/messages" if a.folder else "/me/messages"
    payload = graph("GET", folder, params={
        "$top": a.top, "$orderby": "receivedDateTime desc",
        "$select": "subject,from,receivedDateTime,hasAttachments,isRead,webLink"})
    items = []
    for m in payload.get("value", []):
        frm = ((m.get("from") or {}).get("emailAddress") or {})
        items.append({"subject": m.get("subject"),
                      "sender": frm.get("address"),
                      "received": m.get("receivedDateTime"),
                      "unread": not m.get("isRead"),
                      "has_attachments": m.get("hasAttachments"),
                      "id": m.get("id")})
    out({"folder": a.folder or "all", "count": len(items), "messages": items})


def cmd_mail_get(a):
    m = graph("GET", f"/me/messages/{a.id}")
    out({"subject": m.get("subject"),
         "sender": ((m.get("from") or {}).get("emailAddress") or {}).get("address"),
         "to": [((r.get("emailAddress") or {}).get("address"))
                for r in (m.get("toRecipients") or [])],
         "received": m.get("receivedDateTime"),
         "body": _text((m.get("body") or {}).get("content"), a.max_chars),
         "link": m.get("webLink")})


def cmd_calendar_list(a):
    start = _dt.datetime.now().astimezone()
    end = start + _dt.timedelta(days=a.days)
    payload = graph("GET", "/me/calendarView", params={
        "startDateTime": start.isoformat(), "endDateTime": end.isoformat(),
        "$orderby": "start/dateTime", "$top": 100,
        "$select": "subject,start,end,location,organizer,isAllDay,webLink"},
        headers={"Prefer": f'outlook.timezone="{a.timezone}"'})
    events = [{"subject": e.get("subject"),
               "start": (e.get("start") or {}).get("dateTime"),
               "end": (e.get("end") or {}).get("dateTime"),
               "all_day": e.get("isAllDay"),
               "location": (e.get("location") or {}).get("displayName"),
               "organizer": (((e.get("organizer") or {}).get("emailAddress")
                              or {}).get("address")),
               "id": e.get("id")}
              for e in payload.get("value", [])]
    out({"from": start.date().isoformat(), "days": a.days,
         "timezone": a.timezone,
         "count": len(events), "events": events})


def cmd_calendar_add(a):
    """The one write this CLI performs — deliberately narrow, and gated."""
    body = {
        "subject": a.subject,
        "start": {"dateTime": a.start, "timeZone": a.timezone},
        "end": {"dateTime": a.end, "timeZone": a.timezone},
    }
    if a.body:
        body["body"] = {"contentType": "text", "content": a.body}
    if a.location:
        body["location"] = {"displayName": a.location}
    if a.attendees:
        body["attendees"] = [{"emailAddress": {"address": x.strip()},
                              "type": "required"}
                             for x in a.attendees.split(",") if x.strip()]
    created = graph("POST", "/me/events", body=body, allow_write="calendar")
    out({"created": created.get("id"), "subject": created.get("subject"),
         "start": (created.get("start") or {}).get("dateTime"),
         "attendees_invited": bool(a.attendees),
         "link": created.get("webLink"),
         "note": "An invitation was sent to every attendee listed."})


def cmd_get(a):
    params = dict(p.split("=", 1) for p in (a.param or []))
    out(graph("GET", a.path, params=params or None, all_pages=a.all, ocr=a.ocr))


# ------------------------------------------------------------------- cli ----

def build_parser():
    p = argparse.ArgumentParser(
        prog="microsoft_graph.py",
        description="Search and read Microsoft 365 with the signed-in user's "
                    "own delegated permissions.")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("status", help="preflight: signed in? which scopes?"
                   ).set_defaults(func=cmd_status)
    lg = sub.add_parser("login", help="sign in (opens a browser window)")
    lg.add_argument("--minimal", action="store_true",
                    help="ask only for User.Read + Mail.Read")
    lg.add_argument("--add-scope", action="append",
                    help="request one more scope, keeping the current ones")
    lg.set_defaults(func=cmd_login)
    sub.add_parser("logout", help="delete the local token cache"
                   ).set_defaults(func=cmd_logout)
    sub.add_parser("scopes", help="what is granted, what is missing"
                   ).set_defaults(func=cmd_scopes)
    sub.add_parser("whoami", help="GET /me").set_defaults(func=cmd_whoami)

    s = sub.add_parser("search", help="search mail, files, SharePoint, chats")
    s.add_argument("--query", required=True, help="KQL: words, from:, filetype:")
    s.add_argument("--types", help="comma list; default message,driveItem,chatMessage")
    s.add_argument("--top", type=int, default=15)
    s.add_argument("--start", type=int, default=0, help="paging offset")
    s.add_argument("--raw", action="store_true", help="full Graph hits")
    s.set_defaults(func=cmd_search)

    mail = sub.add_parser("mail").add_subparsers(dest="sub", required=True)
    ml = mail.add_parser("list")
    ml.add_argument("--top", type=int, default=20)
    ml.add_argument("--folder", help="inbox, sentitems, drafts, ...")
    ml.set_defaults(func=cmd_mail_list)
    mg = mail.add_parser("get")
    mg.add_argument("--id", required=True)
    mg.add_argument("--max-chars", type=int, default=8000)
    mg.set_defaults(func=cmd_mail_get)

    cal = sub.add_parser("calendar").add_subparsers(dest="sub", required=True)
    cl = cal.add_parser("list")
    cl.add_argument("--days", type=int, default=7)
    cl.add_argument("--timezone", default="UTC",
                    help="times are shown in this zone, e.g. Europe/London")
    cl.set_defaults(func=cmd_calendar_list)
    ca = cal.add_parser("add", help="create an event (needs Calendars.ReadWrite)")
    ca.add_argument("--subject", required=True)
    ca.add_argument("--start", required=True, help="2026-08-25T10:00:00")
    ca.add_argument("--end", required=True)
    # Required: a wrong default zone would put the meeting at the wrong hour.
    ca.add_argument("--timezone", required=True,
                    help="IANA or Windows zone name of --start/--end, e.g. Europe/London")
    ca.add_argument("--location")
    ca.add_argument("--body")
    ca.add_argument("--attendees", help="comma-separated addresses; they get invited")
    ca.set_defaults(func=cmd_calendar_add)

    g = sub.add_parser("get", help="any Graph GET, e.g. /me/drive/recent")
    g.add_argument("path")
    g.add_argument("--param", action="append", help='repeatable: $top=5')
    g.add_argument("--all", action="store_true", help="follow nextLink (max 10 pages)")
    g.add_argument("--ocr", default="auto", choices=["auto", "server", "cloud", "never"],
                   help="scanned pages: auto = Windows OCR here, server = OCR server, cloud = only after the user agreed")
    g.set_defaults(func=cmd_get)

    return p


def main():
    args = build_parser().parse_args()
    try:
        args.func(args)
    except SystemExit:
        raise
    except GraphError as e:
        fail(e, e.hint)
    except KeyboardInterrupt:
        fail("interrupted")
    except Exception as e:
        fail(f"{type(e).__name__}: {e}")


if __name__ == "__main__":
    main()
