# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Excel round trip for github_tickets: export issues, edit them in Excel, plan the edits.

Sheets of an exported workbook:

* ``Tickets``      -- one row per issue. Blue headers are writable (title, state,
  assignees, labels and the project's fields); grey ones are for reference.
  Single-select fields, iterations and state have drop-downs.
* ``New tickets``  -- each filled row becomes a new issue; its link is written
  into ``Result``, so a row is never created twice.
* ``_original``, ``_lists``, ``_meta`` -- hidden: the state at export time, the
  drop-down sources, and the organisation, project and query.

Planning is a three-way comparison. Only cells you changed since the export
count. A cell someone else changed on GitHub in the meantime is reported as a
conflict and left alone, unless ``force``. A value GitHub already has is not
planned again, so a workbook can be applied more than once.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

from github_tickets import (Change, ConfigError, GitHubClient, NewTicket, Plan, Project, RepoCache, Ticket,
                            check_scope, fetch_tickets, find_tickets, format_number, load_project, parse_field_value,
                            parse_state, resolve_org, resolve_project, split_list, store_plan, validate_changes,
                            validate_new, SEARCH_LIMIT)

SHEET_TICKETS, SHEET_NEW = "Tickets", "New tickets"
SHEET_ORIGINAL, SHEET_LISTS, SHEET_META = "_original", "_lists", "_meta"
REPO, NUMBER, TITLE, STATE, ASSIGNEES, LABELS = "Repo", "#", "Title", "State", "Assignees", "Labels"
UPDATED, URL, ID, BODY, RESULT = "Updated", "URL", "_id", "Body", "Result"
TYPE, ARCHIVED = "Type", "Archived"
READ_ONLY = {REPO, NUMBER, TYPE, ARCHIVED, UPDATED, URL, ID}
STATE_CHOICES = ["open", "closed", "not_planned"]


def _openpyxl() -> Any:
    """openpyxl, with a clear message when it is missing."""
    try:
        import openpyxl  # noqa: PLC0415
        return openpyxl
    except ImportError as exc:
        raise ConfigError("The Excel round trip needs openpyxl: pip install openpyxl") from exc


def norm(value: Any) -> str:
    """A cell value as comparable text."""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float):
        return format_number(value)
    return str(value).strip()


def norm_set(value: Any) -> Dict[str, str]:
    """A list cell -> lower-cased name -> name as written."""
    return {v.lower(): v for v in split_list(value)}


# A text cell starting with one of these is read by Excel as a formula (or, for
# + - @ and control characters, turned into one when the cell is edited). An
# issue title such as '=HYPERLINK(...)' must stay text.
FORMULA_STARTS = ("=", "+", "-", "@", "\t", "\r")


def keep_as_text(ws: Any) -> None:
    """Make every string cell that could be taken for a formula plain text:
    stored as a string (not a formula) and shown with Excel's quote prefix."""
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith(FORMULA_STARTS):
                cell.data_type = "s"
                cell.quotePrefix = True


def columns(project: Optional[Project], board: bool = False) -> List[str]:
    """The columns of the Tickets sheet; ``board`` adds Type and Archived (project scope)."""
    fields = [f.name for f in project.editable_fields()] if project else []
    kinds = [TYPE, ARCHIVED] if board else []
    return [REPO, NUMBER, *kinds, TITLE, STATE, ASSIGNEES, LABELS, *fields, UPDATED, URL, ID]


def row_of(ticket: Ticket, cols: List[str]) -> List[Any]:
    """One issue as a row."""
    base = {REPO: ticket.repo.split("/")[-1], NUMBER: ticket.number or "", TYPE: ticket.kind,
            ARCHIVED: "yes" if ticket.archived else "", TITLE: ticket.title, STATE: ticket.state,
            ASSIGNEES: ", ".join(ticket.assignees), LABELS: ", ".join(ticket.labels),
            UPDATED: ticket.updated_at[:10], URL: ticket.url, ID: ticket.node_id}
    return [base[c] if c in base else ticket.fields.get(c, "") for c in cols]


def write_workbook(path: str, tickets: List[Ticket], project: Optional[Project], org: str, query: str,
                   board: bool = False) -> None:
    """Write the editable workbook; ``board`` for project-scope exports (Type and Archived columns)."""
    openpyxl = _openpyxl()
    from openpyxl.styles import Font, PatternFill  # noqa: PLC0415
    from openpyxl.utils import get_column_letter as letter  # noqa: PLC0415
    from openpyxl.worksheet.datavalidation import DataValidation  # noqa: PLC0415

    writable, read_only, bold = PatternFill("solid", fgColor="DDEBF7"), PatternFill("solid", fgColor="E7E6E6"), Font(bold=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_TICKETS
    cols = columns(project, board)
    ws.append(cols)
    for i, name in enumerate(cols, 1):
        ws.cell(row=1, column=i).font = bold
        ws.cell(row=1, column=i).fill = read_only if name in READ_ONLY else writable
        ws.column_dimensions[letter(i)].width = {TITLE: 60, ASSIGNEES: 22, LABELS: 22, NUMBER: 6, ID: 4}.get(name, 15)
    for t in tickets:
        ws.append(row_of(t, cols))
        if t.url:
            link = ws.cell(row=ws.max_row, column=cols.index(URL) + 1)
            link.hyperlink, link.style = t.url, "Hyperlink"
    ws.column_dimensions[letter(cols.index(ID) + 1)].hidden = True
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{letter(len(cols))}{max(ws.max_row, 2)}"

    new = wb.create_sheet(SHEET_NEW)
    new_cols = [REPO, TITLE, BODY, ASSIGNEES, LABELS, *([f.name for f in project.editable_fields()] if project else []),
                RESULT]
    new.append(new_cols)
    for i, name in enumerate(new_cols, 1):
        new.cell(row=1, column=i).font = bold
        new.cell(row=1, column=i).fill = read_only if name == RESULT else writable
        new.column_dimensions[letter(i)].width = {TITLE: 50, BODY: 50, RESULT: 45}.get(name, 18)
    new.freeze_panes = "A2"

    lists = wb.create_sheet(SHEET_LISTS)
    choices = {STATE: STATE_CHOICES}
    if project:
        choices.update({f.name: f.choices() for f in project.editable_fields() if f.choices()})
    for i, (name, values) in enumerate(choices.items(), 1):
        lists.cell(row=1, column=i, value=name)
        for j, value in enumerate(values, 2):
            lists.cell(row=j, column=i, value=value)
        source = f"='{SHEET_LISTS}'!${letter(i)}$2:${letter(i)}${len(values) + 1}"
        for sheet, sheet_cols, last in ((ws, cols, ws.max_row + 500), (new, new_cols, 500)):
            if name in sheet_cols:
                check = DataValidation(type="list", formula1=source, allow_blank=True, showErrorMessage=False)
                column = letter(sheet_cols.index(name) + 1)
                check.add(f"{column}2:{column}{last}")
                sheet.add_data_validation(check)
    lists.sheet_state = "hidden"

    original = wb.create_sheet(SHEET_ORIGINAL)
    original.append(cols)
    for t in tickets:
        original.append([norm(v) for v in row_of(t, cols)])
    original.sheet_state = "hidden"
    meta = wb.create_sheet(SHEET_META)
    for row in (("org", org), ("project", project.number if project else ""), ("query", query),
                ("exported_at", datetime.now().isoformat(timespec="seconds"))):
        meta.append(list(row))
    meta.sheet_state = "hidden"
    for sheet in wb.worksheets:
        keep_as_text(sheet)
    wb.save(path)


def export_sheet(path: str, query: str = "is:open", org: Optional[str] = None, project: Optional[int] = None,
                 use_project: bool = True, in_project: bool = False, limit: Optional[int] = SEARCH_LIMIT,
                 client: Optional[GitHubClient] = None, where: Optional[Dict[str, Any]] = None,
                 scope: str = "issues", archived: str = "exclude") -> Dict[str, Any]:
    """Export the tickets a search (and ``where``) finds into an editable workbook at ``path``.

    ``scope="project"`` exports the board's items (pull requests and drafts
    too) with no 1000 limit, e.g. ``query="status:Done no:Actual"`` to fill
    in a missing number field.
    """
    gh = client or GitHubClient()
    org = resolve_org(org)
    board = check_scope(scope) == "project"
    proj = resolve_project(gh, org, project, use_project or board or bool(where))
    limit = None if board and limit == SEARCH_LIMIT else limit
    tickets, said = find_tickets(gh, org, proj, query, scope, archived, in_project, limit, where)
    write_workbook(path, tickets, proj, org, said, board)
    return {"path": path, "count": len(tickets), "query": said,
            "project": f"#{proj.number} {proj.title}" if proj else None}


@dataclass
class EditedRow:
    """The cells of one issue that differ from the export: column -> (exported, edited)."""

    node_id: str
    row: int
    cells: Dict[str, Tuple[Any, Any]] = field(default_factory=dict)


@dataclass
class Edits:
    """What a workbook asks for."""

    org: str
    project_number: Optional[int]
    edited: List[EditedRow]
    new_tickets: List[NewTicket]
    problems: List[str]


def _rows(ws: Any) -> Tuple[List[str], List[Tuple[int, Dict[str, Any]]]]:
    """Header and non-empty rows (with their row numbers) of a sheet."""
    values = list(ws.iter_rows(values_only=True))
    if not values:
        return [], []
    header = [norm(h) for h in values[0]]
    out = []
    for number, row in enumerate(values[1:], 2):
        if row and any(norm(v) for v in row):
            out.append((number, {header[i]: row[i] for i in range(min(len(header), len(row))) if header[i]}))
    return header, out


def read_edits(path: str) -> Edits:
    """The changed cells and the new rows of a workbook."""
    wb = _openpyxl().load_workbook(path, data_only=True)
    meta = {norm(r[0]): r[1] for r in wb[SHEET_META].iter_rows(values_only=True) if r and r[0]} \
        if SHEET_META in wb.sheetnames else {}
    org = norm(meta.get("org"))
    number = meta.get("project")
    problems: List[str] = []
    edited: List[EditedRow] = []
    if SHEET_TICKETS in wb.sheetnames and SHEET_ORIGINAL in wb.sheetnames:
        header, rows = _rows(wb[SHEET_TICKETS])
        original = {norm(r.get(ID)): r for _, r in _rows(wb[SHEET_ORIGINAL])[1]}
        writable = [c for c in header if c not in READ_ONLY]
        seen = set()
        for row_number, row in rows:
            node_id = norm(row.get(ID))
            if not node_id:
                problems.append(f"Tickets row {row_number}: no _id -- add new issues on the '{SHEET_NEW}' sheet")
                continue
            if node_id in seen or node_id not in original:
                problems.append(f"Tickets row {row_number}: duplicate or unknown issue, skipped")
                continue
            seen.add(node_id)
            edit = EditedRow(node_id, row_number)
            for column in writable:
                before, after = original[node_id].get(column), row.get(column)
                if column in (ASSIGNEES, LABELS):
                    if set(norm_set(before)) != set(norm_set(after)):
                        edit.cells[column] = (before, after)
                elif norm(before) != norm(after):
                    edit.cells[column] = (before, after)
            if edit.cells:
                edited.append(edit)
    new_tickets: List[NewTicket] = []
    if SHEET_NEW in wb.sheetnames:
        header, rows = _rows(wb[SHEET_NEW])
        fixed = {REPO, TITLE, BODY, ASSIGNEES, LABELS, RESULT}
        for row_number, row in rows:
            if norm(row.get(RESULT)):
                continue                       # created by an earlier run
            repo = norm(row.get(REPO))
            new_tickets.append(NewTicket(
                repo=repo if "/" in repo or not org else f"{org}/{repo}", title=norm(row.get(TITLE)),
                body=norm(row.get(BODY)), assignees=split_list(row.get(ASSIGNEES)), labels=split_list(row.get(LABELS)),
                fields={c: row[c] for c in header if c not in fixed and norm(row.get(c))}, row=row_number))
    return Edits(org, int(number) if number not in (None, "") else None, edited, new_tickets, problems)


def plan_edits(edits: List[EditedRow], live: Dict[str, Ticket], project: Optional[Project],
               force: bool = False) -> Tuple[List[Change], List[str]]:
    """Edited cells -> changes against the issues' current state on GitHub.

    Returns:
        (changes, warnings) -- conflicts and invalid values are warnings.
    """
    changes: List[Change] = []
    warnings: List[str] = []
    for edit in edits:
        t = live.get(edit.node_id)
        if t is None:
            warnings.append(f"Tickets row {edit.row}: the issue is not reachable on GitHub")
            continue
        for column, (before, after) in edit.cells.items():
            where = f"{t.key} ({column})"
            if column in (ASSIGNEES, LABELS):
                old, new = norm_set(before), norm_set(after)
                current = t.assignees if column == ASSIGNEES else t.labels
                have = {v.lower() for v in current}
                kind = "assignees" if column == ASSIGNEES else "labels"
                add = [new[k] for k in new if k not in old and k not in have]
                remove = [v for v in current if v.lower() in old and v.lower() not in new]
                if add:
                    changes.append(Change(t, f"add_{kind}", "", ", ".join(add), value=add))
                if remove:
                    changes.append(Change(t, f"remove_{kind}", "", ", ".join(remove), value=remove))
                continue
            try:
                if column == TITLE:
                    action, name, current, value = "title", None, t.title, norm(after)
                    shown = value
                    if not value:
                        raise ConfigError("a title cannot be empty")
                elif column == STATE:
                    action, name, current = "state", None, t.state
                    value = shown = parse_state(after)
                else:
                    if project is None:
                        raise ConfigError("a project field without a project")
                    project_field = project.field(column)
                    action, name, current = "field", project_field.name, t.fields.get(project_field.name, "")
                    value, shown = parse_field_value(project_field, after)
            except ConfigError as exc:
                warnings.append(f"{where}: {exc}")
                continue
            if norm(current) == norm(shown):
                continue                                   # GitHub already has it
            if norm(current) != norm(before) and not force:
                warnings.append(f"{where}: conflict -- '{norm(before)}' at export, '{norm(current)}' on GitHub now, "
                                f"'{norm(shown)}' in the sheet; skipped (force overwrites)")
                continue
            changes.append(Change(t, action, norm(current), shown, name, value))
    return changes, warnings


def plan_sheet(path: str, force: bool = False, client: Optional[GitHubClient] = None) -> Dict[str, Any]:
    """Plan the edits and new rows of an exported workbook. Changes nothing."""
    gh = client or GitHubClient()
    edits = read_edits(path)
    org = resolve_org(edits.org or None)
    project = load_project(gh, org, edits.project_number) if edits.project_number else None
    live = fetch_tickets(gh, [e.node_id for e in edits.edited], project.number if project else None)
    changes, warnings = plan_edits(edits.edited, live, project, force)
    cache = RepoCache(gh)
    changes, invalid = validate_changes(changes, cache)
    creates = []
    for new in edits.new_tickets:
        problems = validate_new(new, project, cache)
        warnings.extend(problems)
        if not problems:
            creates.append(new)
    plan = Plan(org, project, changes, creates, [*edits.problems, *warnings, *invalid], sheet=path)
    return plan.summary(store_plan(plan))


def write_results(path: str, results: Dict[int, str]) -> Optional[str]:
    """Write each new issue's link (or error) into the Result column, and save.

    When the workbook is open in Excel and locked, the copy goes to
    ``<name>_result.xlsx`` instead. Returns the path written, or ``None``.
    """
    if not results:
        return None
    wb = _openpyxl().load_workbook(path)
    ws = wb[SHEET_NEW]
    column = [norm(c.value) for c in ws[1]].index(RESULT) + 1
    for row, text in results.items():
        ws.cell(row=row, column=column, value=text)
    keep_as_text(ws)
    try:
        wb.save(path)
        return path
    except PermissionError:
        other = (path[:-5] if path.lower().endswith(".xlsx") else path) + "_result.xlsx"
        wb.save(other)
        return other
