# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""GitHub Connector -- let Hermes bulk-manage GitHub issues and their GitHub
Projects fields.

A thin adapter, like its siblings. Everything it exposes lives in
``skills/github-tickets/scripts/github_tickets.py`` (and
``github_tickets_excel.py``), the same files the portable `github-tickets`
Agent Skill ships; `tools/sync_plugins.py` copies them here and CI fails if
they drift. Edit the skill, not this copy.

Nothing here writes on its own. The plan tools change nothing and answer with
a plan id; only `github_tickets_apply` with that id carries the plan out,
exactly as it was shown, and only once.
"""
from pathlib import Path
import json
import sys

# The skill lives in skills/github-tickets/ (the Agent Skills layout every
# platform reads); tools/sync_plugins.py copies it there from .agents/skills/.
_SKILL_DIR = Path(__file__).parent / "skills" / "github-tickets"
_SCRIPTS = _SKILL_DIR / "scripts"

_ORG = {"type": "string", "description": "Organisation login. Default: GITHUB_TICKETS_ORG."}
_PROJECT = {"type": "integer", "description": "Project (board) number. Default: GITHUB_TICKETS_PROJECT, "
                                              "or the only open project."}
_SCOPE = {"type": "string", "enum": ["issues", "project"],
          "description": "issues (default): GitHub issue search, at most 1000 results. project: the project "
                         "board's own items (cards) -- issues, pull requests and drafts, no 1000 limit, and the "
                         "query is the board's filter syntax. Use project for anything about the board."}
_QUERY = {"type": "string", "description": "scope=issues: GitHub issue search, e.g. 'repo:acme/web is:open "
                                           "label:bug assignee:@me' (is:issue and org: are added). "
                                           "scope=project: the board's filter, e.g. 'status:Done no:Actual', "
                                           "'assignee:@me is:open', 'has:Planned iteration:@current'. "
                                           "'Mine' / 'assigned to me' / 'on my name' means assignee:@me, "
                                           "not author:."}
_ARCHIVED = {"type": "string", "enum": ["exclude", "include", "only"],
             "description": "scope=project: leave out archived cards (default), include them, or only them."}
_IN_PROJECT = {"type": "boolean", "description": "scope=issues: only issues that are in the project."}
_WHERE = {"type": "object", "description": "Filter the results by project field (Status, Actual, ...) or by "
                                           "state, type (issue/pr/draft), repo, assignee, label, archived, title. "
                                           "Values: \"Done\" equal; \"\" empty; \"*\" not empty; \"!Done\" not; "
                                           "\"Todo|Done\" either; \">3\", \"<=2\" numbers. "
                                           "E.g. {\"Status\": \"Done\", \"Actual\": \"\"}."}
_NAMES = {"type": "array", "items": {"type": "string"}}
_SEARCH = {"query": _QUERY, "scope": _SCOPE, "archived": _ARCHIVED, "org": _ORG, "project": _PROJECT,
           "in_project": _IN_PROJECT, "where": _WHERE}

PROJECTS_SCHEMA = {
    "type": "object",
    "properties": {"org": _ORG, "project": {"type": "integer", "description":
                   "Give a number to see that project's writable fields, options and iterations."}},
}

LIST_SCHEMA = {
    "type": "object",
    "properties": {
        **_SEARCH,
        "no_project": {"type": "boolean", "description": "scope=issues: issues only, without project fields."},
        "limit": {"type": "integer", "description": "At most this many tickets. Default 200."},
    },
    "required": ["query"],
}

SUMMARY_SCHEMA = {
    "type": "object",
    "properties": {
        **_SEARCH,
        "scope": {**_SCOPE, "description": "project (default here): the board's items; issues: an issue search."},
        "group_by": {**_NAMES, "description": "Fields or built-in keys to group by, e.g. [\"Status\"], "
                                              "[\"assignee\", \"Iteration\"], [\"type\", \"state\"]."},
        "sum": {**_NAMES, "description": "Number fields to add up per group, e.g. [\"Actual\", \"Planned\"]. "
                                         "Each group also says how many have no value."},
    },
}

PLAN_SCHEMA = {
    "type": "object",
    "properties": {
        **_SEARCH,
        "set_fields": {"type": "object", "description": "Project field -> value, e.g. {\"Status\": \"Done\", "
                       "\"Iteration\": \"@next\", \"Actual\": 2}. An empty string clears the field. Iterations take "
                       "a title, a date, @current, @next or @prev."},
        "add_assignees": _NAMES, "remove_assignees": _NAMES, "add_labels": _NAMES, "remove_labels": _NAMES,
        "state": {"type": "string", "enum": ["open", "closed", "not_planned"]},
    },
    "required": ["query"],
}

NEW_SCHEMA = {
    "type": "object",
    "properties": {
        "org": _ORG, "project": _PROJECT,
        "tickets": {"type": "array", "items": {"type": "object", "properties": {
            "repo": {"type": "string", "description": "Repository name, or owner/name."},
            "title": {"type": "string"}, "body": {"type": "string"},
            "assignees": _NAMES, "labels": _NAMES,
            "fields": {"type": "object", "description": "Project field -> value."}},
            "required": ["repo", "title"]}},
    },
    "required": ["tickets"],
}

EXPORT_SCHEMA = {
    "type": "object",
    "properties": {
        "path": {"type": "string", "description": "Where to write the .xlsx workbook."},
        **_SEARCH,
        "no_project": {"type": "boolean", "description": "scope=issues: issues only, without project fields."},
    },
    "required": ["path"],
}

SHEET_SCHEMA = {
    "type": "object",
    "properties": {
        "path": {"type": "string", "description": "A workbook made by github_tickets_export, edited by the user."},
        "force": {"type": "boolean", "description": "Overwrite cells changed on GitHub since the export. "
                                                    "Only when the user asks."},
    },
    "required": ["path"],
}

DELETE_SCHEMA = {
    "type": "object",
    "properties": {"org": _ORG, "number": {"type": "integer", "description": "The project's number, as "
                                                                             "github_projects lists it."}},
    "required": ["number"],
}

APPLY_SCHEMA = {
    "type": "object",
    "properties": {"plan_id": {"type": "string", "description": "The plan_id of a plan the user approved."},
                   "confirm_delete": {"type": "boolean",
                                      "description": "Required (true) for a plan that deletes a project, and only "
                                                     "when the user explicitly asked in the chat to delete that "
                                                     "very project. Leave it out for every other plan."}},
    "required": ["plan_id"],
}


def _load():
    return _import("github_tickets")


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


class _FunctionSchemas:
    """Hermes builds each tool definition from `schema` as an OpenAI function,
    {"name", "description", "parameters"}; the `description=` argument alone
    only feeds its own listings. This wraps the parameter schemas below into
    function schemas; everything else passes through to the real context."""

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
    gt = _load()
    state = {"client": None}

    def client():
        # One client per session: the token is looked up once, writes stay paced.
        if state["client"] is None:
            state["client"] = gt.GitHubClient()
        return state["client"]

    def answer(work):
        """Run a call; a GitHub or input problem comes back as data, not a crash."""
        try:
            return json.dumps({"ok": True, **work()}, ensure_ascii=False, default=str)
        except (gt.GitHubError, gt.ConfigError) as error:
            return json.dumps({"ok": False, "error": str(error)}, ensure_ascii=False)

    def _excel():
        return _import("github_tickets_excel")

    def search(a, default_scope="issues"):
        """The search arguments every reading tool shares."""
        return {"scope": a.get("scope") or default_scope, "archived": a.get("archived") or "exclude",
                "where": a.get("where")}

    # Same contract as every Hermes plugin tool: handler(args_dict, **context).
    def _projects(args=None, **_):
        a = args or {}
        return answer(lambda: gt.projects(a.get("org"), a.get("project"), client()))

    def _list(args=None, **_):
        a = args or {}
        return answer(lambda: gt.list_tickets(a.get("query") or "is:open", a.get("org"), a.get("project"),
                                              not a.get("no_project"), bool(a.get("in_project")),
                                              int(a.get("limit") or 200), client(), **search(a)))

    def _summary(args=None, **_):
        a = args or {}
        return answer(lambda: gt.summarize(a.get("query") or "", a.get("org"), a.get("project"), a.get("group_by"),
                                           a.get("sum"), in_project=bool(a.get("in_project")), client=client(),
                                           **search(a, "project")))

    def _plan(args=None, **_):
        a = args or {}
        return answer(lambda: gt.plan_bulk(a.get("query", ""), a.get("org"), a.get("project"), a.get("set_fields"),
                                           a.get("add_assignees"), a.get("remove_assignees"), a.get("add_labels"),
                                           a.get("remove_labels"), a.get("state"), bool(a.get("in_project")),
                                           client=client(), **search(a)))

    def _plan_new(args=None, **_):
        a = args or {}
        return answer(lambda: gt.plan_create(a.get("tickets") or [], a.get("org"), a.get("project"),
                                             client=client()))

    def _export(args=None, **_):
        a = args or {}
        return answer(lambda: _excel().export_sheet(a.get("path", ""), a.get("query") or "is:open", a.get("org"),
                                                    a.get("project"), not a.get("no_project"),
                                                    bool(a.get("in_project")), client=client(), **search(a)))

    def _plan_sheet(args=None, **_):
        a = args or {}
        return answer(lambda: _excel().plan_sheet(a.get("path", ""), bool(a.get("force")), client()))

    def _plan_delete(args=None, **_):
        a = args or {}
        return answer(lambda: gt.plan_delete_project(int(a.get("number") or 0), a.get("org"), client()))

    def _apply(args=None, **_):
        a = args or {}
        plan_id = a.get("plan_id", "")
        # An unknown plan is reported as such, before any token is looked up.
        return answer(lambda: gt.apply_plan(plan_id, client() if plan_id in gt.PLANS else None,
                                            confirm_delete=bool(a.get("confirm_delete"))))

    # The tool-search catalogue shows the first sentence of each description,
    # cut at 60 characters; tests/test_plugins.py holds every tool to that.
    ctx.register_tool(
        "github_projects", "github", PROJECTS_SCHEMA, _projects,
        description=("List GitHub Projects boards, or one's fields. "
                     "Without a number: every project with its description, item and archived counts and last "
                     "update. With a number: its writable fields (each with its name, so Planned and Actual "
                     "never mix), single-select options and iterations, the current one marked."),
        emoji="\N{CARD INDEX DIVIDERS}",
    )
    ctx.register_tool(
        "github_tickets_list", "github", LIST_SCHEMA, _list,
        description=("Find GitHub tickets, issues or board cards. "
                     "Returns title, state, assignees, labels and project field values by name. scope=project "
                     "reads the board itself (cards, pull requests, drafts, archived on request) with its own "
                     "filter, e.g. 'status:Done no:Actual'; 'my tickets' means assignee:@me. Read-only."),
        emoji="\N{LEFT-POINTING MAGNIFYING GLASS}",
    )
    ctx.register_tool(
        "github_tickets_summary", "github", SUMMARY_SCHEMA, _summary,
        description=("Count and sum GitHub tickets by any field. "
                     "Groups the board's cards (or an issue search) by fields such as Status, assignee, "
                     "Iteration, type or state, and adds up number fields such as Actual and Planned, with "
                     "how many lack a value. Use it for 'how many', 'how much' and 'what is missing'. Read-only."),
        emoji="\N{BAR CHART}",
    )
    ctx.register_tool(
        "github_tickets_plan", "github", PLAN_SCHEMA, _plan,
        description=("Plan a bulk change to GitHub tickets; no writes. "
                     "Applies the same field values, state, assignee and label changes to every ticket or card "
                     "the search (and where) finds, skipping what already holds. Show the plan to the user; "
                     "apply it with github_tickets_apply only after they approve."),
        emoji="\N{MEMO}",
    )
    ctx.register_tool(
        "github_tickets_plan_new", "github", NEW_SCHEMA, _plan_new,
        description=("Plan new GitHub issues; creates nothing. "
                     "Each one is added to the project board with its fields. Show the plan to the user; create "
                     "them with github_tickets_apply only after they approve."),
        emoji="\N{HEAVY PLUS SIGN}",
    )
    ctx.register_tool(
        "github_tickets_export", "github", EXPORT_SCHEMA, _export,
        description=("Export GitHub tickets to an Excel workbook. "
                     "The user edits it (e.g. fills in missing Actual hours: scope=project, query "
                     "'status:Done no:Actual'), adds new issues on its second sheet, and "
                     "github_tickets_plan_sheet reads it back."),
        emoji="\N{OPEN FILE FOLDER}",
    )
    ctx.register_tool(
        "github_tickets_plan_sheet", "github", SHEET_SCHEMA, _plan_sheet,
        description=("Plan the edits made in an exported workbook. "
                     "Only cells the user changed count; cells changed on GitHub since the export are reported "
                     "as conflicts. Writes nothing; apply with github_tickets_apply after approval."),
        emoji="\N{CLIPBOARD}",
    )
    ctx.register_tool(
        "github_project_plan_delete", "github", DELETE_SCHEMA, _plan_delete,
        description=("Plan deleting a GitHub Projects board. "
                     "Looks the project up by number and shows its title and item counts; deletes nothing. "
                     "Deletion cannot be undone: apply with github_tickets_apply and confirm_delete=true only "
                     "after the user explicitly asked to delete that very project by name."),
        emoji="\N{WASTEBASKET}",
    )
    ctx.register_tool(
        "github_tickets_apply", "github", APPLY_SCHEMA, _apply,
        description=("Carry out a plan the user approved. "
                     "Runs exactly the changes, new issues or project deletion of that plan_id, once. Never call "
                     "it before the user said yes to that plan."),
        emoji="\N{WHITE HEAVY CHECK MARK}",
    )

    skill = _SKILL_DIR / "SKILL.md"
    if skill.exists():
        ctx.register_skill(
            "github-tickets", skill,
            description="Bulk-manage GitHub issues, project board cards and their fields: look with "
                        "github_tickets_list or github_tickets_summary, plan with github_tickets_plan, "
                        "github_tickets_plan_new, github_tickets_plan_sheet or github_project_plan_delete, show the "
                        "plan, and apply it with github_tickets_apply only after the user approves.",
        )
