# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""github-tickets without the network: value parsing, planning, the plan/apply
contract, and the Excel round trip. A fake client stands in for GitHub."""
from __future__ import annotations

import sys
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pytest

SCRIPTS = Path(__file__).resolve().parent.parent / ".agents" / "skills" / "github-tickets" / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import github_tickets as gt  # noqa: E402
import github_tickets_excel as gx  # noqa: E402


@pytest.fixture(autouse=True)
def clean_env(monkeypatch):
    for name in ("GITHUB_TOKEN", "GH_TOKEN", "GITHUB_TICKETS_ORG", "GITHUB_TICKETS_PROJECT"):
        monkeypatch.delenv(name, raising=False)
    gt.PLANS.clear()


def make_project() -> gt.Project:
    status = gt.ProjectField("F1", "Status", "SINGLE_SELECT", {"Todo": "o1", "In Progress": "o2", "Done": "o3"})
    iteration = gt.ProjectField("F2", "Iteration", "ITERATION", iterations=[
        gt.Iteration("i1", "Sprint 1", date(2026, 11, 2), 14, completed=True),
        gt.Iteration("i2", "Sprint 2", date(2026, 11, 16), 14),
        gt.Iteration("i3", "Sprint 3", date(2026, 11, 30), 14),
    ])
    estimate = gt.ProjectField("F3", "Estimate", "NUMBER")
    title = gt.ProjectField("F0", "Title", "TITLE")
    return gt.Project("P1", 3, "Roadmap", "https://github.com/orgs/acme/projects/3",
                      {f.name: f for f in (title, status, iteration, estimate)})


def make_ticket(**changes: Any) -> gt.Ticket:
    values: Dict[str, Any] = dict(node_id="I_1", repo="acme/web", number=1, title="First", url="https://github.com/acme/web/issues/1",
                                  state="open", assignees=["jsmith"], labels=["bug"], item_id="PVTI_1",
                                  fields={"Status": "Todo"})
    values.update(changes)
    return gt.Ticket(**values)


class FakeClient:
    """Records every call; answers the few reads the planner makes."""

    def __init__(self, labels: Tuple[str, ...] = ("bug", "sprint"), assignable: Tuple[str, ...] = ("jsmith", "mdoe")):
        self.calls: List[Tuple[str, str, Any]] = []
        self.labels, self.assignable = labels, assignable

    def graphql(self, query: str, variables: Optional[Dict[str, Any]] = None, write: bool = False) -> Dict[str, Any]:
        self.calls.append(("graphql", query.split("(")[0].split("{")[0].strip() or query[:40], variables))
        if "addProjectV2ItemById" in query:
            return {"addProjectV2ItemById": {"item": {"id": "PVTI_new"}}}
        return {}

    def rest(self, method: str, path: str, body: Any = None) -> Any:
        self.calls.append((method, path, body))
        if method == "GET" and path.endswith("/labels?per_page=100&page=1"):
            return [{"name": n} for n in self.labels]
        if method == "GET" and "/assignees/" in path:
            if path.rsplit("/", 1)[1] in self.assignable:
                return None
            raise gt.GitHubError("not assignable", 404)
        if method == "POST" and path.endswith("/issues"):
            return {"node_id": "I_new", "number": 99, "title": body["title"],
                    "html_url": "https://github.com/acme/web/issues/99"}
        return {}


def test_single_select_ignores_case():
    value, shown = gt.parse_field_value(make_project().field("status"), "in progress")
    assert value == {"singleSelectOptionId": "o2"} and shown == "In Progress"


def test_unknown_option_lists_the_choices():
    with pytest.raises(gt.ConfigError, match="Done"):
        gt.parse_field_value(make_project().field("Status"), "Finished")


@pytest.mark.parametrize("raw,expected", [("@current", "Sprint 2"), ("@next", "Sprint 3"), ("@prev", "Sprint 1"),
                                          ("sprint 3", "Sprint 3"), ("2026-11-05", "Sprint 1")])
def test_iterations(raw, expected):
    _, shown = gt.parse_field_value(make_project().field("Iteration"), raw, today=date(2026, 11, 20))
    assert shown == expected


def test_numbers_and_clearing():
    estimate = make_project().field("Estimate")
    assert gt.parse_field_value(estimate, "2,5") == ({"number": 2.5}, "2.5")
    assert gt.parse_field_value(estimate, "") == (None, "")


def test_states_and_lists():
    assert gt.parse_state("Completed") == "closed" and gt.parse_state("not planned") == "not_planned"
    assert gt.split_list("@a, b; a,, c") == ["a", "b", "c"] and gt.split_list(["x", " y "]) == ["x", "y"]


def test_query_gets_its_qualifiers():
    assert gt.build_query("is:open", "acme", 3, True) == "is:open is:issue org:acme project:acme/3"
    assert gt.build_query("repo:acme/web", "acme") == "repo:acme/web is:issue"


def test_no_organisation_is_an_error():
    with pytest.raises(gt.ConfigError, match="GITHUB_TICKETS_ORG"):
        gt.resolve_org(None)


def test_plan_leaves_out_what_already_holds():
    done = make_ticket(node_id="I_2", number=2, fields={"Status": "Done"}, labels=["sprint"])
    changes, errors = gt.plan_changes([make_ticket(), done], make_project(), {"Status": "Done"},
                                      add_labels=["sprint"], remove_assignees=["JSMITH"], state="closed")
    assert not errors
    planned = {(c.ticket.number, c.action) for c in changes}
    assert planned >= {(1, "field"), (1, "add_labels"), (1, "state"), (1, "remove_assignees")}
    assert (2, "field") not in planned and (2, "add_labels") not in planned


def test_where_filters_on_project_fields():
    project = make_project()
    done = make_ticket(node_id="I_2", number=2, fields={"Status": "Done", "Estimate": "3"})
    empty = make_ticket(node_id="I_3", number=3, fields={})
    tickets = [make_ticket(), done, empty]
    assert [t.number for t in gt.filter_tickets(tickets, {"status": "done"}, project)] == [2]
    assert [t.number for t in gt.filter_tickets(tickets, {"Estimate": 3.0}, project)] == [2]
    assert [t.number for t in gt.filter_tickets(tickets, {"Status": ""}, project)] == [3]
    assert gt.filter_tickets(tickets, None, None) == tickets
    with pytest.raises(gt.ConfigError):
        gt.filter_tickets(tickets, {"Nope": "x"}, project)


def test_built_in_title_is_not_a_field():
    node = {"id": "I_1", "number": 1, "title": "T", "url": "u", "state": "OPEN", "repository": {"nameWithOwner": "acme/web"},
            "assignees": {"nodes": []}, "labels": {"nodes": []},
            "projectItems": {"nodes": [{"id": "Y", "project": {"number": 3}, "fieldValues": {"nodes": [
                {"text": "T", "field": {"name": "Title"}}, {"name": "Todo", "field": {"name": "Status"}}]}}]}}
    assert gt.ticket_from_node(node, 3).fields == {"Status": "Todo"}


def test_validation_drops_unknown_labels_and_users():
    changes, _ = gt.plan_changes([make_ticket(labels=[], assignees=[])], None,
                                 add_labels=["Sprint", "nope"], add_assignees=["mdoe", "ghost"])
    valid, warnings = gt.validate_changes(changes, gt.RepoCache(FakeClient()))
    assert {c.action: c.value for c in valid} == {"add_labels": ["sprint"], "add_assignees": ["mdoe"]}
    assert len(warnings) == 2


def test_ticket_takes_only_its_projects_fields():
    node = {"id": "I_9", "number": 9, "title": "T", "url": "u", "state": "CLOSED", "stateReason": "NOT_PLANNED",
            "repository": {"nameWithOwner": "acme/web"}, "assignees": {"nodes": []}, "labels": {"nodes": []},
            "projectItems": {"nodes": [
                {"id": "X", "project": {"number": 1}, "fieldValues": {"nodes": [{"name": "Other", "field": {"name": "Status"}}]}},
                {"id": "Y", "project": {"number": 3}, "fieldValues": {"nodes": [
                    {"name": "Done", "field": {"name": "Status"}}, {"number": 3.0, "field": {"name": "Estimate"}}, {}]}},
            ]}}
    t = gt.ticket_from_node(node, 3)
    assert t.state == "not_planned" and t.item_id == "Y" and t.fields == {"Status": "Done", "Estimate": "3"}


def test_a_plan_runs_once_and_exactly_as_shown():
    project = make_project()
    outside = make_ticket(node_id="I_5", number=5, item_id=None, fields={})
    changes, _ = gt.plan_changes([make_ticket(), outside], project, {"Status": "Done"}, state="closed")
    plan = gt.Plan("acme", project, changes, [gt.NewTicket("acme/web", "New one", fields={"Status": "Todo"})], [])
    summary = plan.summary(gt.store_plan(plan))
    assert summary["change_count"] == 4 and summary["creates"][0]["title"] == "New one"
    assert "approve" in summary["next"]

    client = FakeClient()
    result = gt.apply_plan(summary["plan_id"], client)
    assert result["applied"] == 4 and not result["failed"]
    assert result["created"][0]["url"].endswith("/99")
    assert ("PATCH", "/repos/acme/web/issues/1", {"state": "closed", "state_reason": "completed"}) in client.calls
    assert outside.item_id == "PVTI_new"   # added to the project before its field was set
    with pytest.raises(gt.ConfigError, match="No plan"):
        gt.apply_plan(summary["plan_id"], client)


def test_bulk_needs_a_query():
    with pytest.raises(gt.ConfigError, match="search"):
        gt.plan_bulk("  ", org="acme", client=FakeClient())


def _edit(path: Path, sheet: str, column: str, row: int, value: Any) -> None:
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    ws.cell(row=row, column=[c.value for c in ws[1]].index(column) + 1, value=value)
    wb.save(path)


def test_excel_round_trip(tmp_path):
    pytest.importorskip("openpyxl")
    project = make_project()
    first = make_ticket()
    second = make_ticket(node_id="I_2", number=2, title="Second", fields={"Status": "Todo", "Estimate": "3"})
    path = tmp_path / "tickets.xlsx"
    gx.write_workbook(str(path), [first, second], project, "acme", "is:open")

    _edit(path, "Tickets", "Status", 2, "Done")
    _edit(path, "Tickets", "Labels", 2, "bug, sprint")
    _edit(path, "Tickets", "Estimate", 3, 5)
    _edit(path, "Tickets", "Title", 3, "Second, renamed")
    _edit(path, "New tickets", "Repo", 2, "web")
    _edit(path, "New tickets", "Title", 2, "A new issue")
    _edit(path, "New tickets", "Status", 2, "Todo")

    edits = gx.read_edits(str(path))
    assert edits.org == "acme" and edits.project_number == 3 and not edits.problems
    assert {e.node_id for e in edits.edited} == {"I_1", "I_2"}

    # Someone renamed the second issue on GitHub after the export: a conflict.
    live = {"I_1": first, "I_2": make_ticket(node_id="I_2", number=2, title="Renamed elsewhere",
                                             fields={"Status": "Todo", "Estimate": "3"})}
    changes, warnings = gx.plan_edits(edits.edited, live, project)
    assert sorted((c.ticket.number, c.action, c.new) for c in changes) == [
        (1, "add_labels", "sprint"), (1, "field", "Done"), (2, "field", "5")]
    assert len(warnings) == 1 and "conflict" in warnings[0]
    assert [c.action for c in gx.plan_edits(edits.edited, live, project, force=True)[0]].count("title") == 1

    # Already on GitHub: not planned again.
    live["I_1"] = make_ticket(fields={"Status": "Done"}, labels=["bug", "sprint"])
    assert [c.ticket.number for c in gx.plan_edits(edits.edited, live, project)[0]] == [2]

    [new] = edits.new_tickets
    assert new.repo == "acme/web" and new.fields == {"Status": "Todo"}
    gx.write_results(str(path), {new.row: "https://github.com/acme/web/issues/99"})
    assert gx.read_edits(str(path)).new_tickets == []


@pytest.mark.parametrize("title", ['=HYPERLINK("https://evil.example/","x")', "+1+1", "-2+3", "@SUM(A1)",
                                   "\tTab first", "\rCR first"])
def test_export_writes_formula_like_titles_as_text(tmp_path, title):
    openpyxl = pytest.importorskip("openpyxl")
    path = tmp_path / "tickets.xlsx"
    gx.write_workbook(str(path), [make_ticket(title=title)], make_project(), "acme", "is:open")
    wb = openpyxl.load_workbook(path)
    for sheet in ("Tickets", "_original"):
        ws = wb[sheet]
        cell = ws.cell(row=2, column=[c.value for c in ws[1]].index("Title") + 1)
        # _original keeps the trimmed value the round trip compares against; XML reads CR as LF.
        expected = title.replace("\r", "\n") if sheet == "Tickets" else title.strip()
        assert cell.data_type == "s" and cell.value == expected
        if sheet == "Tickets":
            assert cell.quotePrefix
    # Read back unchanged: the title is not reported as an edit.
    assert gx.read_edits(str(path)).edited == []


def test_ordinary_titles_keep_their_style(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    path = tmp_path / "tickets.xlsx"
    gx.write_workbook(str(path), [make_ticket(title="Plain title")], make_project(), "acme", "is:open")
    ws = openpyxl.load_workbook(path)["Tickets"]
    assert not ws.cell(row=2, column=[c.value for c in ws[1]].index("Title") + 1).quotePrefix


# --------------------------------------------------------------------------- board scope, where, summary, delete

def _item(content: Optional[Dict[str, Any]], values: List[Dict[str, Any]], archived: bool = False) -> Dict[str, Any]:
    return {"id": "PVTI_" + (content or {}).get("id", "x"), "isArchived": archived,
            "fieldValues": {"nodes": values}, "content": content}


def _issue_node(node_id: str, number: int) -> Dict[str, Any]:
    return {"__typename": "Issue", "id": node_id, "number": number, "title": f"Issue {number}",
            "url": f"https://github.com/acme/web/issues/{number}", "state": "OPEN",
            "repository": {"nameWithOwner": "acme/web"}, "assignees": {"nodes": [{"login": "jsmith"}]},
            "labels": {"nodes": []}}


def test_board_items_cover_pull_requests_drafts_and_archived():
    pr = {"__typename": "PullRequest", "id": "PR_1", "number": 7, "title": "Fix", "url": "u", "state": "MERGED",
          "repository": {"nameWithOwner": "acme/web"}, "assignees": {"nodes": []}, "labels": {"nodes": []}}
    draft = {"__typename": "DraftIssue", "id": "DI_1", "title": "An idea", "assignees": {"nodes": []}}
    estimate = {"number": 2.0, "field": {"name": "Estimate"}}
    merged = gt.ticket_from_item(_item(pr, [estimate]))
    idea = gt.ticket_from_item(_item(draft, [], archived=True))
    assert gt.ticket_from_item(_item(None, [])) is None          # content the token cannot see
    assert (merged.kind, merged.state, merged.fields, merged.item_id) == ("pr", "merged", {"Estimate": "2"}, "PVTI_PR_1")
    assert (idea.kind, idea.archived, idea.key) == ("draft", True, "draft:An idea")


class BoardClient(FakeClient):
    """Serves two pages of board items and the organisation's project list."""

    def graphql(self, query: str, variables: Optional[Dict[str, Any]] = None, write: bool = False) -> Dict[str, Any]:
        self.calls.append(("graphql", query[:30], variables))
        if "items(first: $n" in query:
            first = variables["cur"] is None
            done = {"name": "Done", "field": {"name": "Status"}}
            nodes = [_item(_issue_node("I_1", 1), [done])] if first else \
                [_item(_issue_node("I_2", 2), [done, {"number": 3.0, "field": {"name": "Estimate"}}])]
            return {"organization": {"projectV2": {"items": {
                "totalCount": 2, "nodes": nodes, "pageInfo": {"hasNextPage": first, "endCursor": "c1"}}}}}
        if "projectsV2" in query:
            return {"organization": {"projectsV2": {"nodes": [
                {"id": "PVT_9", "number": 9, "title": "Old board", "shortDescription": "", "closed": False,
                 "url": "https://github.com/orgs/acme/projects/9", "updatedAt": "2024-04-15T10:00:00Z",
                 "items": {"totalCount": 4}, "archivedItems": {"totalCount": 1}}],
                "pageInfo": {"hasNextPage": False, "endCursor": None}}}}
        if "deleteProjectV2" in query:
            return {"deleteProjectV2": {"projectV2": {"id": variables["p"]}}}
        return super().graphql(query, variables, write)


def test_board_scope_pages_through_items_with_the_board_filter():
    client = BoardClient()
    tickets, said = gt.find_tickets(client, "acme", make_project(), "status:Done no:Estimate", "project",
                                    where={"Estimate": ""})
    assert [t.number for t in tickets] == [1] and said.startswith("project #3 items: status:Done")
    sent = [c[2] for c in client.calls if c[1].startswith("query($org")]
    assert sent[0]["q"] == "status:Done no:Estimate" and sent[0]["a"] == ["NOT_ARCHIVED"] and sent[1]["cur"] == "c1"
    with pytest.raises(gt.ConfigError, match="scope"):
        gt.find_tickets(client, "acme", make_project(), "", "board")
    with pytest.raises(gt.ConfigError, match="archived"):
        gt.project_items(client, "acme", 3, archived="maybe")


@pytest.mark.parametrize("values,spec,expected", [
    (["3"], "*", True), ([], "*", False), ([], "", True), (["3"], "", False),
    (["Done"], "!done", False), (["Todo"], "!Done", True), ([], "!", False), (["x"], "!", True),
    (["Todo"], "todo|done", True), (["2.5"], ">2", True), (["2.5"], "<=2", False), ([], ">0", False),
    (["jsmith", "mdoe"], "MDOE", True), (["jsmith", "mdoe"], "!mdoe", False), (["3"], 3.0, True),
    (["Todo"], ["Done", "Todo"], True)])
def test_where_operators(values, spec, expected):
    assert gt.matches(values, spec) is expected


def test_where_knows_built_in_keys():
    project = make_project()
    pr = make_ticket(node_id="PR_1", number=7, kind="pr", state="merged", assignees=[], labels=["bug", "ui"])
    draft = make_ticket(node_id="D_1", number=0, kind="draft", state="draft", archived=True, labels=[])
    tickets = [make_ticket(), pr, draft]
    assert [t.number for t in gt.filter_tickets(tickets, {"type": "pr"}, project)] == [7]
    assert [t.number for t in gt.filter_tickets(tickets, {"assignee": "!jsmith"}, project)] == [7]
    assert [t.number for t in gt.filter_tickets(tickets, {"labels": "ui"}, None)] == [7]
    assert [t.number for t in gt.filter_tickets(tickets, {"archived": True}, None)] == [0]
    assert [t.number for t in gt.filter_tickets(tickets, {"title": "fir"}, None)] == [1, 7, 0]
    with pytest.raises(gt.ConfigError, match="Built in"):
        gt.filter_tickets(tickets, {"Colour": "red"}, project)


def test_summary_counts_and_sums_by_group():
    project = make_project()
    tickets = [make_ticket(fields={"Status": "Done", "Estimate": "2"}, assignees=["jsmith", "mdoe"]),
               make_ticket(node_id="I_2", number=2, fields={"Status": "Done", "Estimate": "1.5"}, assignees=["mdoe"]),
               make_ticket(node_id="I_3", number=3, fields={"Status": "Todo"}, assignees=[])]
    out = gt.summarize_tickets(tickets, project, ["assignee"], ["estimate"])
    assert out["total"] == {"count": 3, "sums": {"Estimate": 3.5}, "missing": {"Estimate": 1}}
    groups = {g["group"]["assignee"]: g for g in out["groups"]}
    assert groups["mdoe"]["count"] == 2 and groups["mdoe"]["sums"]["Estimate"] == 3.5
    assert groups["(empty)"]["missing"]["Estimate"] == 1
    assert gt.summarize_tickets(tickets, project, ["Status", "state"])["groups"][0]["group"] == \
        {"Status": "Done", "state": "open"}
    with pytest.raises(gt.ConfigError, match="number"):
        gt.summarize_tickets(tickets, project, [], ["Status"])


def test_drafts_and_merged_pull_requests_skip_what_they_cannot_take():
    draft = make_ticket(node_id="D_1", number=0, kind="draft", state="draft", labels=[], assignees=[])
    merged = make_ticket(node_id="PR_1", number=7, kind="pr", state="merged", labels=[])
    changes, _ = gt.plan_changes([draft, merged], make_project(), {"Status": "Done"}, add_labels=["bug"],
                                 state="open")
    valid, warnings = gt.validate_changes(changes, gt.RepoCache(FakeClient()))
    assert {(c.ticket.kind, c.action) for c in valid} == {("draft", "field"), ("pr", "field"), ("pr", "add_labels")}
    assert len(warnings) == 3       # draft: label and state; merged pull request: state


def test_deleting_a_project_is_a_plan_that_names_it():
    client = BoardClient()
    summary = gt.plan_delete_project(9, "acme", client)
    assert summary["delete_projects"][0]["title"] == "Old board" and "id" not in summary["delete_projects"][0]
    assert "cannot be undone" in summary["next"] and "4 item(s)" in summary["warnings"][0]
    assert not any("deleteProjectV2" in str(c) for c in client.calls)
    # Applying a deletion needs confirm_delete as well; without it the plan is kept.
    with pytest.raises(gt.ConfigError, match="confirm_delete"):
        gt.apply_plan(summary["plan_id"], client)
    assert not any("deleteProjectV2" in str(c) for c in client.calls)
    result = gt.apply_plan(summary["plan_id"], client, confirm_delete=True)
    assert result["deleted_projects"] == ["#9 Old board"]
    assert any(c[2] == {"p": "PVT_9"} for c in client.calls)
    with pytest.raises(gt.ConfigError, match="No project #5"):
        gt.plan_delete_project(5, "acme", client)
