# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Microsoft Graph Connector — give Hermes read access to the signed-in
user's own Microsoft 365 content.

A thin adapter, like its sibling. Everything it exposes lives in
``skills/m365-graph/scripts/microsoft_graph.py``, the same file the portable `m365-graph` Agent
Skill ships; `tools/sync_plugins.py` copies it here and CI fails if the two
drift. Edit the skill, not this copy.

The read-only posture is enforced in that module, not here: `graph()` refuses
any non-GET call unless the user enabled a write area in MSGRAPH_ALLOW_WRITE,
the call names that area and the request path belongs to it. This plugin
exposes no write tool at all, so nothing it registers can change anything in
the tenant.

Sign-in needs an app registration of your own: MSGRAPH_CLIENT_ID (and
MSGRAPH_TENANT_ID). Without it every tool answers with the setup steps.
"""
from pathlib import Path
import json
import sys

# The skill lives in skills/m365-graph/ (the Agent Skills layout every platform reads);
# tools/sync_plugins.py copies it there from .agents/skills/m365-graph/.
_SKILL_DIR = Path(__file__).parent / "skills" / "m365-graph"
_SCRIPTS = _SKILL_DIR / "scripts"

SEARCH_SCHEMA = {
    "type": "object",
    "properties": {
        "query": {
            "type": "string",
            "description": (
                "Keyword query (KQL): bare words, or from:, subject:, "
                "filetype:, \"exact phrase\", AND/OR/NOT. Keyword matching, "
                "not semantic -- use words that literally appear."
            ),
        },
        "types": {
            "type": "string",
            "description": (
                "Comma-separated entity types to search. message (mail), "
                "driveItem and listItem (OneDrive and SharePoint), chatMessage "
                "(Teams chats), event, person. "
                "Default: message,driveItem,chatMessage"
            ),
        },
        "top": {"type": "integer", "description": "How many results per type. Default 15."},
    },
    "required": ["query"],
}

GET_SCHEMA = {
    "type": "object",
    "properties": {
        "path": {
            "type": "string",
            "description": "Graph path beginning with a slash. OneDrive root is /me/drive/root/children. A file is /me/drive/items/<id>/content.",
        },
        "params": {
            "type": "object",
            "description": "Optional query string parameters, for example {\"$top\": 5}.",
        },
        "ocr": {
            "type": "string",
            "enum": ["auto", "server", "cloud", "never"],
            "description": "For a PDF /content, scanned pages. auto: Windows OCR on this machine. "
                           "server: your own OCR server (OCR_URL), better for tables; use it when the "
                           "auto text looks wrong. cloud: the cloud model, only after the user agreed.",
        },
    },
    "required": ["path"],
}

NO_ARGS_SCHEMA = {"type": "object", "properties": {}}


def _import(name: str):
    """The skill's module `name`, from this plugin's own copy. Another copy of
    the skill (an older install, a skills folder) may sit earlier on sys.path,
    and a plugin update in a running Hermes re-runs this file but keeps
    sys.modules: a module loaded from anywhere else, or from a file changed
    since, is dropped with its siblings and imported again from here."""
    import importlib
    here = str(_SCRIPTS)
    if not sys.path or sys.path[0] != here:
        if here in sys.path:
            sys.path.remove(here)
        sys.path.insert(0, here)
    path = _SCRIPTS / f"{name}.py"
    module = sys.modules.get(name)
    if module is not None and not _is_current(module, path):
        for sibling in _SCRIPTS.glob("*.py"):
            sys.modules.pop(sibling.stem, None)
        module = None
    if module is None:
        importlib.invalidate_caches()
        module = importlib.import_module(name)
        module._plugin_copy = (str(path.resolve()), path.stat().st_mtime_ns)
    return module


def _is_current(module, path: Path) -> bool:
    try:
        return getattr(module, "_plugin_copy", None) == (str(path.resolve()), path.stat().st_mtime_ns)
    except OSError:
        return False


def _load():
    return _import("microsoft_graph")


class _FunctionSchemas:
    """Hermes builds each tool definition from `schema` as an OpenAI function,
    {"name", "description", "parameters"}; the `description=` argument alone
    only feeds its own listings. Handing it the bare parameter schema left the
    model with tools that had no description and no parameters. This wraps the
    parameter schemas below into function schemas; everything else passes
    through to the real context."""

    def __init__(self, ctx):
        self._ctx = ctx

    def __getattr__(self, name):
        return getattr(self._ctx, name)

    def register_tool(self, name, toolset, schema, handler, *args, **kwargs):
        if "parameters" not in schema:
            schema = {"name": name, "description": kwargs.get("description", ""),
                      "parameters": schema}
        return self._ctx.register_tool(name, toolset, schema, handler, *args, **kwargs)


def register(ctx):
    ctx = _FunctionSchemas(ctx)
    mg = _load()

    def _error(error):
        # The module's GraphError carries a hint for the model; anything else
        # is reported by type so a crash never surfaces as a traceback.
        hint = getattr(error, "hint", "")
        message = str(error) if isinstance(error, mg.GraphError) else             f"{type(error).__name__}: {error}"
        return json.dumps({"ok": False, "error": message, "hint": hint}, ensure_ascii=False)

    def m365_status() -> str:
        """Configured? Signed in? Which scopes were granted, which are missing?"""
        try:
            mg.client_id()
        except mg.GraphError as error:
            return json.dumps({"signed_in": False, "configured": False,
                               "detail": str(error), "hint": error.hint}, ensure_ascii=False)
        granted = sorted(mg.granted_scopes())
        missing = [s for s in mg.READ_SCOPES if s not in granted]
        return json.dumps(
            {"signed_in": bool(granted), "configured": True, "granted": granted,
             "missing": missing, "write_areas_enabled": sorted(mg.enabled_write_areas())},
            ensure_ascii=False,
        )

    def m365_login() -> str:
        """Sign in. Opens a browser window, so the user has to be present."""
        try:
            mg.login()
        except Exception as error:
            return _error(error)
        return m365_status()

    def m365_search(query: str, types: str = "", top: int = 15) -> str:
        """Search the user's own mail, files, SharePoint and Teams chats."""
        kinds = [t.strip() for t in types.split(",") if t.strip()] or None
        try:
            return json.dumps(mg.search(query, types=kinds, top=top), ensure_ascii=False, default=str)
        except Exception as error:
            return _error(error)

    def m365_get(path: str, params: dict | None = None, ocr: str = "auto") -> str:
        """Any Microsoft Graph GET. Writes are refused inside the module."""
        try:
            return json.dumps(mg.graph("GET", path, params=params, ocr=ocr or "auto"),
                              ensure_ascii=False, default=str)
        except Exception as error:
            return _error(error)

    # Same contract as every Hermes plugin tool: handler(args_dict, **context).
    # The typed functions above stay the implementation; these unpack for the
    # dispatcher.
    def _status(args=None, **_):
        return m365_status()

    def _login(args=None, **_):
        return m365_login()

    def _search(args=None, **_):
        a = args or {}
        return m365_search(a.get("query", ""), a.get("types", ""), a.get("top", 15))

    def _get(args=None, **_):
        a = args or {}
        return m365_get(a.get("path", ""), a.get("params"), a.get("ocr") or "auto")

    ctx.register_tool(
        "m365_status", "m365", NO_ARGS_SCHEMA, _status,
        description=(
            # The tool-search catalogue shows the first sentence, cut at 60
            # characters; tests/test_plugins.py holds every tool to that.
            "Check Microsoft 365 sign-in and granted permissions. "
            "Call this before the first search, so a "
            "missing consent is reported rather than looking like an empty result."
        ),
        emoji="\N{IDENTIFICATION CARD}",
    )

    ctx.register_tool(
        "m365_login", "m365", NO_ARGS_SCHEMA, _login,
        description=(
            "Sign in to Microsoft 365. Opens a browser window and needs the user "
            "present, so only call it when m365_status says they are not signed in."
        ),
        emoji="\N{KEY}",
    )

    ctx.register_tool(
        "m365_search", "m365", SEARCH_SCHEMA, _search,
        description=(
            "Search your Microsoft 365 mail, files, chats and calendar. "
            "Covers the signed-in user's Outlook mail, OneDrive and SharePoint "
            "documents, Teams chats and calendar. Returns only what "
            "that user can already see. Read-only."
        ),
        emoji="\N{LEFT-POINTING MAGNIFYING GLASS}",
    )

    ctx.register_tool(
        "m365_get", "m365", GET_SCHEMA, _get,
        description=(
            "Read OneDrive folders and files, or any Graph GET path. "
            "List a folder with /me/drive/root/children or /me/drive/items/<id>/children. "
            "The answer is count, folders and files; report those and do not recount. "
            "Read a Word, Excel or PDF file with /me/drive/items/<id>/content. "
            "Do not open the file in the browser and do not call /preview. "
            "Read-only: non-GET calls are refused."
        ),
        emoji="\N{GLOBE WITH MERIDIANS}",
    )

    skill = _SKILL_DIR / "SKILL.md"
    if skill.exists():
        ctx.register_skill(
            "m365-graph", skill,
            description="List the signed-in user's OneDrive and open a folder with m365_get /me/drive/root/children. Read a Word, Excel or PDF file with /me/drive/items/<id>/content. Report count, folders and files as returned. Do not open the file in the browser.",
        )
