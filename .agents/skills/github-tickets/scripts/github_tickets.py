# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Bulk-manage GitHub issues and their GitHub Projects (V2) fields.

One module, two ways in:

* a Python API for agents and the Hermes plugin -- every write is first a
  *plan* (``plan_*`` returns a ``plan_id`` and the exact changes), and only
  ``apply_plan(plan_id)`` changes anything, so what runs is what was shown;
* a command line (``python github_tickets.py --help``) where every writing
  command is a dry run until ``--yes``.

What it reads, two scopes:

* ``issues``  -- a GitHub issue search (``repo:``, ``label:``, ``assignee:@me``
  ...), at most 1000 results, issues only;
* ``project`` -- the project board's own items, filtered on GitHub with the
  board's filter syntax (``status:Done no:Actual assignee:@me``): issues, pull
  requests and draft items, archived ones on request, with no 1000 limit.

``where`` filters further on the results (``Actual=`` empty, ``Actual=*``
not empty, ``!Done``, ``>3``, ``Todo|Done``), and :func:`summarize` counts and
sums by any field.

What it changes: project fields (single select, iteration, number, date,
text), title, open/closed state, assignees, labels, new issues (added to the
project with their fields), and -- planned like everything else -- deleting a
whole project. It talks to the GitHub GraphQL and REST APIs with the Python
standard library only; the Excel round trip lives in
``github_tickets_excel.py`` and needs ``openpyxl``.

Configuration (environment):

* ``GITHUB_TOKEN`` or ``GH_TOKEN`` -- otherwise the GitHub CLI's token
  (``gh auth token``). Project fields need the ``project`` scope
  (``read:project`` to read); issues need ``repo``.
* ``GITHUB_TICKETS_ORG`` -- the organisation, unless ``org`` is passed.
* ``GITHUB_TICKETS_PROJECT`` -- the project number, unless ``project`` is
  passed. With neither, the organisation's only open project is used.
"""
from __future__ import annotations

import argparse
import json
import logging
import os
import re
import secrets
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

log = logging.getLogger("github_tickets")

API_URL = "https://api.github.com"
MAX_RETRIES = 5
SEARCH_LIMIT = 1000          # GitHub search returns no more than this
PLAN_TTL_SECONDS = 3600      # a plan older than this has to be made again
EDITABLE_KINDS = {"SINGLE_SELECT", "ITERATION", "NUMBER", "DATE", "TEXT"}
SCOPES = ("issues", "project")
ARCHIVED_STATES = {"exclude": ["NOT_ARCHIVED"], "include": ["ARCHIVED", "NOT_ARCHIVED"], "only": ["ARCHIVED"]}
# Ticket properties ``where`` and ``group_by`` know besides the project's fields.
BUILT_IN_KEYS = ("state", "type", "repo", "assignee", "label", "archived", "title")


# --------------------------------------------------------------------------- client

class GitHubError(RuntimeError):
    """A GitHub API failure (HTTP status or GraphQL ``errors``)."""

    def __init__(self, message: str, status: Optional[int] = None, payload: Any = None) -> None:
        """Keep the HTTP status and the raw payload for diagnosis."""
        super().__init__(message)
        self.status = status
        self.payload = payload


class ConfigError(ValueError):
    """Missing or invalid configuration or input (organisation, project, field value)."""


def resolve_token() -> str:
    """The token from ``GITHUB_TOKEN``/``GH_TOKEN``, else from ``gh auth token``."""
    for name in ("GITHUB_TOKEN", "GH_TOKEN"):
        if os.getenv(name):
            return os.environ[name]
    try:
        out = subprocess.run(["gh", "auth", "token"], capture_output=True, text=True, timeout=20)
        if out.returncode == 0 and out.stdout.strip():
            return out.stdout.strip()
    except (OSError, subprocess.SubprocessError) as exc:
        log.debug("gh auth token did not run: %s", exc)
    raise ConfigError("No GitHub token: set GITHUB_TOKEN, or sign in with the GitHub CLI "
                      "(gh auth login, then gh auth refresh -s project).")


class GitHubClient:
    """A thin GraphQL + REST client with retries and paced writes.

    Writes are spaced ``write_interval`` seconds apart to stay under GitHub's
    secondary rate limit; 429, 5xx and rate-limit 403 answers are retried.
    """

    def __init__(self, token: Optional[str] = None, api_url: str = API_URL, write_interval: float = 0.35) -> None:
        """Create a client; without ``token`` it is resolved from the environment."""
        self.token = token or resolve_token()
        self.api_url = api_url.rstrip("/")
        self.write_interval = write_interval
        self._last_write = 0.0

    def _pace(self) -> None:
        """Keep the minimum gap between two writes."""
        wait = self.write_interval - (time.monotonic() - self._last_write)
        if wait > 0:
            time.sleep(wait)
        self._last_write = time.monotonic()

    def _request(self, method: str, url: str, body: Optional[Any] = None) -> Any:
        """One HTTP request with a JSON body, retried on rate limits and server errors."""
        data = json.dumps(body).encode("utf-8") if body is not None else None
        headers = {"Authorization": f"Bearer {self.token}", "Accept": "application/vnd.github+json",
                   "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "github-tickets"}
        if data is not None:
            headers["Content-Type"] = "application/json"
        for attempt in range(1, MAX_RETRIES + 1):
            request = urllib.request.Request(url, data=data, method=method, headers=headers)
            try:
                with urllib.request.urlopen(request, timeout=60) as response:
                    raw = response.read()
                    return json.loads(raw) if raw else None
            except urllib.error.HTTPError as exc:
                text = exc.read().decode("utf-8", errors="replace")
                limited = exc.code == 429 or (exc.code == 403 and (
                    "rate limit" in text.lower() or exc.headers.get("X-RateLimit-Remaining") == "0"))
                if (limited or exc.code >= 500) and attempt < MAX_RETRIES:
                    retry_after = exc.headers.get("Retry-After")
                    delay = float(retry_after) if retry_after else min(60.0, 2.0 ** attempt)
                    log.warning("%s %s -> HTTP %s, retrying in %.0fs (%d/%d)",
                                method, url, exc.code, delay, attempt, MAX_RETRIES)
                    time.sleep(delay)
                    continue
                try:
                    payload: Any = json.loads(text)
                except ValueError:
                    payload = text
                message = payload.get("message") if isinstance(payload, dict) else text[:300]
                raise GitHubError(f"{method} {url} -> HTTP {exc.code}: {message}", exc.code, payload) from exc
            except urllib.error.URLError as exc:
                if attempt < MAX_RETRIES:
                    log.warning("network error (%s), retrying (%d/%d)", exc.reason, attempt, MAX_RETRIES)
                    time.sleep(2.0 ** attempt)
                    continue
                raise GitHubError(f"{method} {url} -> network error: {exc.reason}") from exc
        raise GitHubError(f"{method} {url} failed after {MAX_RETRIES} attempts")

    def graphql(self, query: str, variables: Optional[Dict[str, Any]] = None, write: bool = False) -> Dict[str, Any]:
        """Run a GraphQL query or mutation and return its ``data``."""
        if write:
            self._pace()
        response = self._request("POST", f"{self.api_url}/graphql", {"query": query, "variables": variables or {}})
        errors = response.get("errors")
        if errors:
            if any(e.get("type") == "INSUFFICIENT_SCOPES" for e in errors):
                raise GitHubError("The token lacks the GitHub Projects scope. Run: gh auth refresh -s project "
                                  "(or give the token the 'project' scope), or work without the project.",
                                  payload=errors)
            messages = "; ".join(dict.fromkeys(e.get("message", str(e)) for e in errors))
            raise GitHubError(f"GraphQL error: {messages}", payload=errors)
        return response.get("data") or {}

    def rest(self, method: str, path: str, body: Optional[Any] = None) -> Any:
        """A REST call; ``path`` starts with a slash, e.g. ``/repos/o/r/issues/1``."""
        if method.upper() != "GET":
            self._pace()
        return self._request(method.upper(), f"{self.api_url}{path}", body)


# --------------------------------------------------------------------------- project

_PROJECT_GQL = """
query($org: String!, $num: Int!) {
  organization(login: $org) {
    projectV2(number: $num) {
      id number title url closed
      fields(first: 60) {
        nodes {
          ... on ProjectV2FieldCommon { id name dataType }
          ... on ProjectV2SingleSelectField { options { id name } }
          ... on ProjectV2IterationField {
            configuration {
              iterations { id title startDate duration }
              completedIterations { id title startDate duration }
            }
          }
        }
      }
    }
  }
}
"""

_PROJECTS_GQL = """
query($org: String!, $cur: String) {
  organization(login: $org) {
    projectsV2(first: 50, after: $cur) {
      nodes {
        id number title shortDescription closed url updatedAt
        items { totalCount }
        archivedItems: items(archivedStates: [ARCHIVED]) { totalCount }
      }
      pageInfo { hasNextPage endCursor }
    }
  }
}
"""


@dataclass
class Iteration:
    """One iteration (sprint) of an iteration field."""

    id: str
    title: str
    start: date
    duration: int
    completed: bool = False

    @property
    def end(self) -> date:
        """The first day after the iteration."""
        return self.start + timedelta(days=self.duration)

    def contains(self, day: date) -> bool:
        """True when ``day`` falls inside the iteration."""
        return self.start <= day < self.end


@dataclass
class ProjectField:
    """A project field: its id, kind, and the options or iterations it offers."""

    id: str
    name: str
    kind: str
    options: Dict[str, str] = field(default_factory=dict)   # option name -> id
    iterations: List[Iteration] = field(default_factory=list)

    @property
    def editable(self) -> bool:
        """Whether this tool can write the field."""
        return self.kind in EDITABLE_KINDS

    def choices(self) -> List[str]:
        """The values a single-select or iteration field accepts."""
        if self.kind == "SINGLE_SELECT":
            return list(self.options)
        if self.kind == "ITERATION":
            return [it.title for it in sorted(self.iterations, key=lambda i: i.start)]
        return []


@dataclass
class Project:
    """An organisation's GitHub Project (V2)."""

    id: str
    number: int
    title: str
    url: str
    fields: Dict[str, ProjectField]

    def field(self, name: str) -> ProjectField:
        """A field by name, ignoring case.

        Raises:
            ConfigError: no such field (the message lists the writable ones).
        """
        for field_name, project_field in self.fields.items():
            if field_name.lower() == name.strip().lower():
                return project_field
        raise ConfigError(f"No field '{name}' in project '{self.title}'. Writable fields: "
                          + ", ".join(f.name for f in self.editable_fields()))

    def editable_fields(self) -> List[ProjectField]:
        """The writable fields, in project order."""
        return [f for f in self.fields.values() if f.editable]

    def describe(self, today: Optional[date] = None) -> Dict[str, Any]:
        """The project and its writable fields as plain data."""
        today = today or date.today()
        out = []
        for f in self.editable_fields():
            entry: Dict[str, Any] = {"name": f.name, "type": f.kind.lower()}
            if f.kind == "SINGLE_SELECT":
                entry["options"] = list(f.options)
            if f.kind == "ITERATION":
                entry["iterations"] = [{"title": it.title, "start": it.start.isoformat(), "end": it.end.isoformat(),
                                        "current": it.contains(today)}
                                       for it in sorted(f.iterations, key=lambda i: i.start)[-10:]]
            out.append(entry)
        return {"number": self.number, "title": self.title, "url": self.url, "fields": out}


def _to_date(raw: Any) -> date:
    """``YYYY-MM-DD`` text, a ``date`` or a ``datetime`` -> ``date``."""
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    return datetime.strptime(str(raw).strip().replace(".", "-").rstrip("-"), "%Y-%m-%d").date()


def resolve_iteration(project_field: ProjectField, raw: Any, today: Optional[date] = None) -> Iteration:
    """An iteration by title, by a date inside it, or ``@current``/``@next``/``@prev``.

    Raises:
        ConfigError: no iteration matches.
    """
    today = today or date.today()
    iterations = sorted(project_field.iterations, key=lambda i: i.start)
    key = "" if isinstance(raw, (date, datetime)) else str(raw).strip().lower()
    if key == "@current":
        found = [it for it in iterations if it.contains(today)]
        if found:
            return found[0]
        raise ConfigError(f"No current iteration ({today}) in '{project_field.name}'.")
    if key == "@next":
        found = [it for it in iterations if it.start > today]
        if found:
            return found[0]
        raise ConfigError(f"No iteration after {today} in '{project_field.name}'.")
    if key in ("@prev", "@previous"):
        found = [it for it in iterations if it.end <= today]
        if found:
            return found[-1]
        raise ConfigError(f"No iteration before {today} in '{project_field.name}'.")
    for it in iterations:
        if it.title.lower() == key:
            return it
    try:
        day: Optional[date] = _to_date(raw)
    except ValueError:
        day = None
    for it in iterations:
        if day is not None and it.contains(day):
            return it
    raise ConfigError(f"Unknown iteration '{raw}'. Choose one of: "
                      + ", ".join(i.title for i in iterations[-8:]) + ", or @current/@next/@prev.")


def format_number(number: float) -> str:
    """A number as text, without a decimal point when it is whole."""
    return str(int(number)) if float(number).is_integer() else f"{number:g}"


def parse_field_value(project_field: ProjectField, raw: Any,
                      today: Optional[date] = None) -> Tuple[Optional[Dict[str, Any]], str]:
    """A user value -> (GraphQL ``ProjectV2FieldValue``, or ``None`` to clear; display text).

    Raises:
        ConfigError: the value does not fit the field.
    """
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        return None, ""
    kind = project_field.kind
    if kind == "SINGLE_SELECT":
        wanted = str(raw).strip().lower()
        for name, option_id in project_field.options.items():
            if name.lower() == wanted:
                return {"singleSelectOptionId": option_id}, name
        raise ConfigError(f"Unknown {project_field.name} '{raw}'. Choose one of: " + ", ".join(project_field.options))
    if kind == "ITERATION":
        iteration = resolve_iteration(project_field, raw, today)
        return {"iterationId": iteration.id}, iteration.title
    if kind == "NUMBER":
        try:
            number = float(raw) if isinstance(raw, (int, float)) else float(str(raw).strip().replace(",", "."))
        except ValueError as exc:
            raise ConfigError(f"{project_field.name} takes a number, not '{raw}'.") from exc
        return {"number": number}, format_number(number)
    if kind == "DATE":
        try:
            day = _to_date(raw)
        except ValueError as exc:
            raise ConfigError(f"{project_field.name} takes a date (YYYY-MM-DD), not '{raw}'.") from exc
        return {"date": day.isoformat()}, day.isoformat()
    if kind == "TEXT":
        return {"text": str(raw)}, str(raw)
    raise ConfigError(f"Field '{project_field.name}' ({kind.lower()}) cannot be written.")


def load_project(client: GitHubClient, org: str, number: int) -> Project:
    """A project by number, with its fields.

    Raises:
        ConfigError: the project does not exist or is not visible to the token.
    """
    data = client.graphql(_PROJECT_GQL, {"org": org, "num": int(number)})
    node = (data.get("organization") or {}).get("projectV2")
    if not node:
        raise ConfigError(f"Project {org} #{number} not found.")
    fields: Dict[str, ProjectField] = {}
    for f in node["fields"]["nodes"]:
        if not f or "id" not in f:
            continue
        pf = ProjectField(f["id"], f["name"], f.get("dataType") or "OTHER")
        for option in f.get("options") or []:
            pf.options[option["name"]] = option["id"]
        configuration = f.get("configuration") or {}
        for key, completed in (("iterations", False), ("completedIterations", True)):
            for it in configuration.get(key) or []:
                pf.iterations.append(Iteration(it["id"], it["title"], _to_date(it["startDate"]),
                                               int(it["duration"]), completed))
        fields[pf.name] = pf
    return Project(node["id"], node["number"], node["title"], node["url"], fields)


def list_projects(client: GitHubClient, org: str, with_ids: bool = False) -> List[Dict[str, Any]]:
    """Every project of the organisation: number, title, description, closed, last update,
    active and archived item counts, url (and the node id with ``with_ids``)."""
    out: List[Dict[str, Any]] = []
    cursor: Optional[str] = None
    while True:
        connection = client.graphql(_PROJECTS_GQL, {"org": org, "cur": cursor})["organization"]["projectsV2"]
        for n in connection["nodes"]:
            entry = {"number": n["number"], "title": n["title"], "description": n.get("shortDescription") or "",
                     "closed": n["closed"], "updated": (n.get("updatedAt") or "")[:10],
                     "items": n["items"]["totalCount"],
                     "archived_items": (n.get("archivedItems") or {}).get("totalCount", 0), "url": n["url"]}
            if with_ids:
                entry["id"] = n["id"]
            out.append(entry)
        if not connection["pageInfo"]["hasNextPage"]:
            return out
        cursor = connection["pageInfo"]["endCursor"]


# --------------------------------------------------------------------------- tickets

# Every field value names its field: without ``field { name }`` two number
# fields (say Planned and Actual) cannot be told apart.
_FIELD_VALUES = """
      fieldValues(first: 40) {
        nodes {
          ... on ProjectV2ItemFieldTextValue { text field { ... on ProjectV2FieldCommon { name } } }
          ... on ProjectV2ItemFieldNumberValue { number field { ... on ProjectV2FieldCommon { name } } }
          ... on ProjectV2ItemFieldDateValue { date field { ... on ProjectV2FieldCommon { name } } }
          ... on ProjectV2ItemFieldSingleSelectValue { name field { ... on ProjectV2FieldCommon { name } } }
          ... on ProjectV2ItemFieldIterationValue { title field { ... on ProjectV2FieldCommon { name } } }
        }
      }
"""
_PROJECT_ITEMS = "projectItems(first: 20, includeArchived: true) { nodes { id isArchived project { number } " \
                 + _FIELD_VALUES + " } }"
_DRAFT_ITEMS = "projectV2Items(first: 20) { nodes { id isArchived project { number } " + _FIELD_VALUES + " } }"
_PEOPLE = "assignees(first: 20) { nodes { login } } "
_ISSUE_CORE = ("__typename id number title url state stateReason updatedAt repository { nameWithOwner } "
               + _PEOPLE + "labels(first: 50) { nodes { name } } ")
_PR_CORE = ("__typename id number title url state updatedAt repository { nameWithOwner } "
            + _PEOPLE + "labels(first: 50) { nodes { name } } ")
_DRAFT_CORE = "__typename id title updatedAt " + _PEOPLE


def _issue_selection(with_project: bool) -> str:
    """The GraphQL selection of one issue."""
    return _ISSUE_CORE + (_PROJECT_ITEMS if with_project else "")


def _content_selection(with_project: bool) -> str:
    """Inline fragments for an issue, a pull request or a draft item, by node."""
    extra = _PROJECT_ITEMS if with_project else ""
    return ("... on Issue { " + _ISSUE_CORE + extra + " } ... on PullRequest { " + _PR_CORE + extra + " } "
            "... on DraftIssue { " + _DRAFT_CORE + (_DRAFT_ITEMS if with_project else "") + " }")


@dataclass
class Ticket:
    """An issue, pull request or draft item, with its field values in the chosen project."""

    node_id: str
    repo: str                     # owner/name; empty for a draft
    number: int
    title: str
    url: str
    state: str                    # open | closed | not_planned | merged | draft
    assignees: List[str] = field(default_factory=list)
    labels: List[str] = field(default_factory=list)
    updated_at: str = ""
    item_id: Optional[str] = None
    fields: Dict[str, str] = field(default_factory=dict)   # field name -> display value
    kind: str = "issue"           # issue | pr | draft
    archived: bool = False        # the project item is archived

    @property
    def key(self) -> str:
        """Short reference: ``repo#number``, or ``draft:<title>``."""
        if self.kind == "draft":
            return f"draft:{self.title[:24]}"
        return f"{self.repo.split('/')[-1]}#{self.number}"

    def as_dict(self) -> Dict[str, Any]:
        """Plain data for a tool answer."""
        out = {"ticket": self.key, "type": self.kind, "repo": self.repo, "number": self.number, "title": self.title,
               "state": self.state, "assignees": self.assignees, "labels": self.labels,
               "fields": self.fields, "in_project": self.item_id is not None, "url": self.url}
        if self.archived:
            out["archived"] = True
        return out


def _display(value_node: Dict[str, Any]) -> Optional[str]:
    """The display text of one project field value."""
    for key in ("name", "title", "date", "text"):
        if value_node.get(key) is not None:
            return str(value_node[key])
    if value_node.get("number") is not None:
        return format_number(float(value_node["number"]))
    return None


def _ticket_core(node: Dict[str, Any]) -> Ticket:
    """An issue, pull request or draft node -> :class:`Ticket`, without project values."""
    typename = node.get("__typename") or "Issue"
    people = [a["login"] for a in (node.get("assignees") or {}).get("nodes") or []]
    if typename == "DraftIssue":
        return Ticket(node["id"], "", 0, node.get("title") or "", "", "draft", people,
                      updated_at=node.get("updatedAt") or "", kind="draft")
    raw_state = node.get("state")
    if raw_state == "OPEN":
        state = "open"
    elif raw_state == "MERGED":
        state = "merged"
    else:
        state = "not_planned" if node.get("stateReason") == "NOT_PLANNED" else "closed"
    return Ticket(node["id"], node["repository"]["nameWithOwner"], node["number"], node["title"], node["url"],
                  state, people, [label["name"] for label in (node.get("labels") or {}).get("nodes") or []],
                  node.get("updatedAt") or "", kind="pr" if typename == "PullRequest" else "issue")


def _read_item(ticket: Ticket, item: Dict[str, Any]) -> None:
    """Take a project item's id, archived flag and field values into ``ticket``."""
    ticket.item_id = item["id"]
    ticket.archived = bool(item.get("isArchived"))
    for value_node in (item.get("fieldValues") or {}).get("nodes") or []:
        name = ((value_node or {}).get("field") or {}).get("name")
        value = _display(value_node or {})
        if name and name != "Title" and value is not None:   # Title is the issue's own
            ticket.fields[name] = value


def ticket_from_node(node: Dict[str, Any], project_number: Optional[int]) -> Ticket:
    """A GraphQL issue (or pull request, draft) node -> :class:`Ticket`, with the given project's field values."""
    ticket = _ticket_core(node)
    if project_number is not None:
        items = node.get("projectItems") or node.get("projectV2Items") or {}
        for item in items.get("nodes") or []:
            if (item.get("project") or {}).get("number") == project_number:
                _read_item(ticket, item)
                break
    return ticket


def ticket_from_item(item: Dict[str, Any]) -> Optional[Ticket]:
    """A project item node (with its ``content``) -> :class:`Ticket`; ``None`` when the content is hidden."""
    content = item.get("content")
    if not content or "id" not in content:
        return None                      # e.g. an issue in a repository the token cannot see
    ticket = _ticket_core(content)
    _read_item(ticket, item)
    return ticket


_ITEMS_GQL = ("query($org: String!, $num: Int!, $cur: String, $n: Int!, $q: String, "
              "$a: [ProjectV2ItemArchivedState!]) { organization(login: $org) { projectV2(number: $num) { "
              "items(first: $n, after: $cur, query: $q, archivedStates: $a) { totalCount "
              "pageInfo { hasNextPage endCursor } nodes { id isArchived " + _FIELD_VALUES
              + " content { " + _content_selection(False) + " } } } } } }")


def project_items(client: GitHubClient, org: str, project_number: int, query: str = "",
                  archived: str = "exclude", limit: Optional[int] = None) -> List[Ticket]:
    """The project board's items -- issues, pull requests and drafts -- that its own filter finds.

    ``query`` is the board's filter syntax, the same as in the project's
    search box: ``status:Done no:Actual assignee:@me is:open repo:acme/web``.
    ``archived`` is ``exclude`` (default), ``include`` or ``only``.

    Raises:
        ConfigError: an unknown ``archived`` value.
    """
    if archived not in ARCHIVED_STATES:
        raise ConfigError(f"archived takes exclude, include or only, not '{archived}'.")
    out: List[Ticket] = []
    cursor: Optional[str] = None
    while limit is None or len(out) < limit:
        variables = {"org": org, "num": int(project_number), "cur": cursor, "n": 100,
                     "q": query.strip() or None, "a": ARCHIVED_STATES[archived]}
        data = client.graphql(_ITEMS_GQL, variables)
        project = (data.get("organization") or {}).get("projectV2")
        if not project:
            raise ConfigError(f"Project {org} #{project_number} not found.")
        connection = project["items"]
        out.extend(t for t in (ticket_from_item(n) for n in connection["nodes"] if n) if t is not None)
        if not connection["pageInfo"]["hasNextPage"]:
            break
        cursor = connection["pageInfo"]["endCursor"]
    return out if limit is None else out[:limit]


def build_query(query: str, org: str, project_number: Optional[int] = None, in_project: bool = False) -> str:
    """Complete a search with ``is:issue``, ``org:`` and, on request, ``project:``."""
    text = query.strip()
    low = text.lower()
    parts = [text] if text else []
    if not re.search(r"\b(is|type):(issue|pr|pull-request)\b", low):
        parts.append("is:issue")
    if "org:" not in low and "repo:" not in low:
        parts.append(f"org:{org}")
    if in_project and project_number is not None and "project:" not in low:
        parts.append(f"project:{org}/{project_number}")
    return " ".join(parts)


def search_tickets(client: GitHubClient, query: str, project_number: Optional[int],
                   limit: int = SEARCH_LIMIT) -> List[Ticket]:
    """Every issue a search finds (up to ``limit``), with project field values."""
    gql = ("query($q: String!, $cur: String, $n: Int!) { search(query: $q, type: ISSUE, first: $n, after: $cur) "
           "{ issueCount nodes { " + _content_selection(project_number is not None) + " } "
           "pageInfo { hasNextPage endCursor } } }")
    out: List[Ticket] = []
    cursor: Optional[str] = None
    while len(out) < limit:
        connection = client.graphql(gql, {"q": query, "cur": cursor, "n": min(50, limit - len(out))})["search"]
        if cursor is None and connection["issueCount"] > SEARCH_LIMIT:
            log.warning("the search matches %d issues; GitHub returns at most %d -- narrow it, "
                        "or use scope=project", connection["issueCount"], SEARCH_LIMIT)
        out.extend(ticket_from_node(n, project_number) for n in connection["nodes"] if n and "id" in n)
        if not connection["pageInfo"]["hasNextPage"]:
            break
        cursor = connection["pageInfo"]["endCursor"]
    return out


def norm_text(value: Any) -> str:
    """Lower-cased, trimmed text for comparisons; whole numbers without a decimal point."""
    if isinstance(value, float):
        value = format_number(value)
    return str(value if value is not None else "").strip().lower()


_BUILT_IN_ALIASES = {"assignees": "assignee", "labels": "label", "kind": "type"}


def resolve_key(name: str, project: Optional[Project]) -> Tuple[str, str]:
    """A ``where`` / ``group_by`` key -> ("field", field name) or ("built_in", key).

    Project fields win over the built-in keys (state, type, repo, assignee,
    label, archived, title), so a project field called "Type" is that field.

    Raises:
        ConfigError: neither a project field nor a built-in key.
    """
    wanted = name.strip().lower()
    if project is not None:
        for field_name in project.fields:
            if field_name.lower() == wanted and field_name != "Title":
                return "field", field_name
    key = _BUILT_IN_ALIASES.get(wanted, wanted)
    if key in BUILT_IN_KEYS:
        return "built_in", key
    fields = ", ".join(f for f in (project.fields if project else {}) if f != "Title") or "(no project)"
    raise ConfigError(f"Unknown field '{name}'. Project fields: {fields}. Built in: {', '.join(BUILT_IN_KEYS)}.")


def ticket_values(ticket: Ticket, kind: str, key: str) -> List[str]:
    """The values of one key on one ticket; several for assignees and labels, none when empty."""
    if kind == "field":
        value = ticket.fields.get(key, "")
        return [value] if value != "" else []
    if key == "assignee":
        return list(ticket.assignees)
    if key == "label":
        return list(ticket.labels)
    if key == "repo":
        return [ticket.repo] if ticket.repo else []
    if key == "archived":
        return ["true" if ticket.archived else "false"]
    if key == "type":
        return [ticket.kind]
    return [getattr(ticket, key) or ""] if getattr(ticket, key) else []


def _number(text: str) -> Optional[float]:
    """Text -> number, or ``None``."""
    try:
        return float(text.replace(",", "."))
    except ValueError:
        return None


def value_matches(value: str, spec: str) -> bool:
    """One value against one condition (both already lower-cased).

    ``*`` not empty, ``""`` empty, ``>3`` ``<=2.5`` numbers, ``a|b`` either,
    otherwise equal.
    """
    if spec == "*":
        return value != ""
    if "|" in spec:
        return any(value_matches(value, part.strip()) for part in spec.split("|"))
    compare = re.fullmatch(r"(>=|<=|>|<)\s*(-?[\d.,]+)", spec)
    if compare:
        number, limit = _number(value), _number(compare.group(2))
        if number is None or limit is None:
            return False
        op = compare.group(1)
        return {">": number > limit, "<": number < limit, ">=": number >= limit, "<=": number <= limit}[op]
    return value == spec


def matches(values: List[str], spec: Any, contains: bool = False) -> bool:
    """Whether a ticket's values meet one ``where`` condition.

    ``!`` in front negates (``!Done``; ``!`` alone means not empty). A list
    value means any of them. With several values (assignees, labels) one
    match is enough. ``contains`` (for titles) matches part of the text.
    """
    if isinstance(spec, (list, tuple)):
        return any(matches(values, s, contains) for s in spec)
    if isinstance(spec, bool):
        spec = "true" if spec else "false"
    text = norm_text(spec)
    if text.startswith("!"):
        return not matches(values, text[1:], contains)
    normalised = [norm_text(v) for v in values]
    if not normalised:
        return text == "" if contains else value_matches("", text)
    if contains and text not in ("", "*"):
        return any(text in v for v in normalised)
    return any(value_matches(v, text) for v in normalised)


def filter_tickets(tickets: Iterable[Ticket], where: Optional[Dict[str, Any]],
                   project: Optional[Project]) -> List[Ticket]:
    """Keep the tickets that meet every ``where`` condition (ignoring case).

    Keys are project fields or built-in keys (see :func:`resolve_key`).
    Values: ``""`` empty, ``*`` not empty, ``!x`` not x, ``a|b`` either,
    ``>3`` ``<=2`` numbers, else equal (titles: contains).

    Raises:
        ConfigError: an unknown key.
    """
    if not where:
        return list(tickets)
    keys = [(resolve_key(name, project), value) for name, value in where.items()]
    return [t for t in tickets
            if all(matches(ticket_values(t, kind, key), value, contains=(key == "title"))
                   for (kind, key), value in keys)]


def summarize_tickets(tickets: Sequence[Ticket], project: Optional[Project], group_by: Sequence[str] = (),
                      sum_fields: Sequence[str] = (), max_groups: int = 200) -> Dict[str, Any]:
    """Count (and sum number fields) by any keys.

    A ticket with two assignees or labels counts in both groups when grouped
    by them. Empty values form the group ``(empty)``. ``missing`` counts the
    tickets with no value in a summed field.

    Raises:
        ConfigError: an unknown key, or a sum over a field that is not a number.
    """
    keys = [resolve_key(name, project) for name in group_by]
    sums = []
    for name in sum_fields:
        kind, key = resolve_key(name, project)
        if kind != "field" or (project is not None and project.fields[key].kind != "NUMBER"):
            raise ConfigError(f"Only number fields can be summed, not '{name}'.")
        sums.append(key)

    def blank() -> Dict[str, Any]:
        return {"count": 0, "sums": {s: 0.0 for s in sums}, "missing": {s: 0 for s in sums}}

    def add(bucket: Dict[str, Any], ticket: Ticket) -> None:
        bucket["count"] += 1
        for s in sums:
            number = _number(ticket.fields.get(s, ""))
            if number is None:
                bucket["missing"][s] += 1
            else:
                bucket["sums"][s] += number

    groups: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    total = blank()
    for t in tickets:
        add(total, t)
        combos: List[Tuple[str, ...]] = [()]
        for kind, key in keys:
            values = ticket_values(t, kind, key) or ["(empty)"]
            combos = [c + (v,) for c in combos for v in values]
        for combo in combos:
            add(groups.setdefault(combo, blank()), t)

    def tidy(bucket: Dict[str, Any]) -> Dict[str, Any]:
        out = {"count": bucket["count"]}
        if sums:
            out["sums"] = {k: round(v, 4) for k, v in bucket["sums"].items()}
            out["missing"] = bucket["missing"]
        return out

    names = [key for _, key in keys]
    rows = [{"group": dict(zip(names, combo)), **tidy(bucket)}
            for combo, bucket in sorted(groups.items(), key=lambda kv: (-kv[1]["count"], kv[0]))]
    out: Dict[str, Any] = {"total": tidy(total)}
    if keys:
        out["groups"] = rows[:max_groups]
        if len(rows) > max_groups:
            out["groups_left_out"] = len(rows) - max_groups
    return out


def fetch_tickets(client: GitHubClient, node_ids: Iterable[str], project_number: Optional[int]) -> Dict[str, Ticket]:
    """Fresh state of issues, pull requests and drafts by node id, fifty at a time."""
    ids = list(dict.fromkeys(i for i in node_ids if i))
    gql = "query($ids: [ID!]!) { nodes(ids: $ids) { " + _content_selection(project_number is not None) + " } }"
    out: Dict[str, Ticket] = {}
    for start in range(0, len(ids), 50):
        for n in client.graphql(gql, {"ids": ids[start:start + 50]}).get("nodes") or []:
            if n and "id" in n:
                out[n["id"]] = ticket_from_node(n, project_number)
    return out


# --------------------------------------------------------------------------- changes

STATES = {"open": "open", "reopen": "open", "reopened": "open",
          "closed": "closed", "close": "closed", "completed": "closed", "done": "closed",
          "not_planned": "not_planned", "not planned": "not_planned"}

ACTION_LABELS = {"field": "field", "title": "title", "state": "state", "add_assignees": "+assignee",
                 "remove_assignees": "-assignee", "add_labels": "+label", "remove_labels": "-label"}


def parse_state(raw: Any) -> str:
    """``open`` / ``closed`` / ``not_planned`` (and a few synonyms).

    Raises:
        ConfigError: anything else.
    """
    key = str(raw or "").strip().lower()
    if key in STATES:
        return STATES[key]
    raise ConfigError(f"Unknown state '{raw}': use open, closed or not_planned.")


def split_list(raw: Any) -> List[str]:
    """A comma or semicolon separated list (or a list) -> unique, non-empty items in order."""
    if raw is None:
        return []
    items = raw if isinstance(raw, (list, tuple)) else str(raw).replace(";", ",").split(",")
    return list(dict.fromkeys(str(p).strip().lstrip("@") for p in items if str(p).strip()))


@dataclass
class Change:
    """One planned change to one issue."""

    ticket: Ticket
    action: str                   # field | title | state | add_/remove_assignees | add_/remove_labels
    old: str
    new: str
    field_name: Optional[str] = None
    value: Any = None             # GraphQL field value, list of names, or state

    def as_dict(self) -> Dict[str, Any]:
        """Plain data for a plan."""
        out: Dict[str, Any] = {"ticket": self.ticket.key, "action": ACTION_LABELS.get(self.action, self.action)}
        if self.field_name:
            out["field"] = self.field_name
        if self.action.startswith(("add_", "remove_")):
            out["names"] = self.new
        else:
            out["from"], out["to"] = self.old, self.new
        out["url"] = self.ticket.url
        return out

    def describe(self) -> str:
        """One readable line."""
        what = self.field_name or ACTION_LABELS.get(self.action, self.action)
        if self.action.startswith(("add_", "remove_")):
            return f"{self.ticket.key:<22} {what:<14} {self.new}"
        return f"{self.ticket.key:<22} {what:<14} {self.old or '-'} -> {self.new or '-'}"


@dataclass
class NewTicket:
    """An issue to create."""

    repo: str
    title: str
    body: str = ""
    assignees: List[str] = field(default_factory=list)
    labels: List[str] = field(default_factory=list)
    fields: Dict[str, Any] = field(default_factory=dict)   # project field -> raw value
    row: Optional[int] = None                              # source row in a sheet

    def as_dict(self) -> Dict[str, Any]:
        """Plain data for a plan."""
        return {"repo": self.repo, "title": self.title, "assignees": self.assignees, "labels": self.labels,
                "fields": {k: str(v) for k, v in self.fields.items()}}


class RepoCache:
    """Per-repository lookups used to validate a plan: labels and assignable users."""

    def __init__(self, client: GitHubClient) -> None:
        """An empty cache over ``client``."""
        self.client = client
        self._labels: Dict[str, Dict[str, str]] = {}
        self._assignable: Dict[Tuple[str, str], bool] = {}

    def labels(self, repo: str) -> Dict[str, str]:
        """The repository's labels: lower-cased name -> exact name."""
        if repo not in self._labels:
            names: Dict[str, str] = {}
            page = 1
            while True:
                batch = self.client.rest("GET", f"/repos/{repo}/labels?per_page=100&page={page}") or []
                names.update({label["name"].lower(): label["name"] for label in batch})
                if len(batch) < 100:
                    break
                page += 1
            self._labels[repo] = names
        return self._labels[repo]

    def resolve_labels(self, repo: str, wanted: Sequence[str]) -> Tuple[List[str], List[str]]:
        """(existing labels with their exact names, unknown names)."""
        known = self.labels(repo)
        return [known[w.lower()] for w in wanted if w.lower() in known], [w for w in wanted if w.lower() not in known]

    def assignable(self, repo: str, login: str) -> bool:
        """Whether ``login`` can be assigned to the repository's issues."""
        key = (repo, login.lower())
        if key not in self._assignable:
            try:
                self.client.rest("GET", f"/repos/{repo}/assignees/{urllib.parse.quote(login)}")
                self._assignable[key] = True
            except GitHubError as exc:
                if exc.status != 404:
                    raise
                self._assignable[key] = False
        return self._assignable[key]


def plan_changes(tickets: Iterable[Ticket], project: Optional[Project], set_fields: Optional[Dict[str, Any]] = None,
                 add_assignees: Sequence[str] = (), remove_assignees: Sequence[str] = (),
                 add_labels: Sequence[str] = (), remove_labels: Sequence[str] = (),
                 state: Optional[str] = None) -> Tuple[List[Change], List[str]]:
    """The same change for many issues; what already holds is left out.

    Returns:
        (changes, errors) -- errors are bad field names or values.
    """
    changes: List[Change] = []
    errors: List[str] = []
    parsed: Dict[str, Tuple[Optional[Dict[str, Any]], str]] = {}
    for name, raw in (set_fields or {}).items():
        if project is None:
            errors.append(f"Field '{name}' needs a project.")
            continue
        try:
            project_field = project.field(name)
            parsed[project_field.name] = parse_field_value(project_field, raw)
        except ConfigError as exc:
            errors.append(str(exc))
    try:
        target_state = parse_state(state) if state else None
    except ConfigError as exc:
        errors.append(str(exc))
        target_state = None
    drop_assignees = {r.lower() for r in remove_assignees}
    drop_labels = {r.lower() for r in remove_labels}
    for t in tickets:
        for name, (value, display) in parsed.items():
            if t.fields.get(name, "") != display:
                changes.append(Change(t, "field", t.fields.get(name, ""), display, name, value))
        if target_state and target_state != t.state:
            changes.append(Change(t, "state", t.state, target_state, value=target_state))
        have = {a.lower() for a in t.assignees}
        add = [a for a in add_assignees if a.lower() not in have]
        if add:
            changes.append(Change(t, "add_assignees", "", ", ".join(add), value=add))
        remove = [a for a in t.assignees if a.lower() in drop_assignees]
        if remove:
            changes.append(Change(t, "remove_assignees", "", ", ".join(remove), value=remove))
        have = {label.lower() for label in t.labels}
        add = [label for label in add_labels if label.lower() not in have]
        if add:
            changes.append(Change(t, "add_labels", "", ", ".join(add), value=add))
        remove = [label for label in t.labels if label.lower() in drop_labels]
        if remove:
            changes.append(Change(t, "remove_labels", "", ", ".join(remove), value=remove))
    return changes, errors


def unsupported(change: Change) -> Optional[str]:
    """Why a change cannot be made to this kind of ticket, or ``None``."""
    t = change.ticket
    if t.kind == "draft" and change.action not in ("field", "title"):
        return "a draft item takes only project fields and a title"
    if t.kind == "pr" and change.action == "state":
        if t.state == "merged":
            return "a merged pull request cannot change state"
        if change.value == "not_planned":
            return "a pull request closes without a reason; use closed"
    return None


def validate_changes(changes: List[Change], cache: RepoCache) -> Tuple[List[Change], List[str]]:
    """Drop labels that do not exist, users who cannot be assigned, and changes the kind of
    ticket does not take (drafts, merged pull requests), with a warning each."""
    valid: List[Change] = []
    warnings: List[str] = []
    for change in changes:
        reason = unsupported(change)
        if reason:
            warnings.append(f"{change.ticket.key}: {reason}; skipped")
            continue
        repo = change.ticket.repo
        if change.action == "add_labels":
            ok, bad = cache.resolve_labels(repo, change.value)
            if bad:
                warnings.append(f"{change.ticket.key}: no such label in {repo}: {', '.join(bad)}")
            if not ok:
                continue
            change.value, change.new = ok, ", ".join(ok)
        elif change.action == "add_assignees":
            ok = [a for a in change.value if cache.assignable(repo, a)]
            bad = [a for a in change.value if a not in ok]
            if bad:
                warnings.append(f"{change.ticket.key}: cannot be assigned in {repo}: {', '.join(bad)}")
            if not ok:
                continue
            change.value, change.new = ok, ", ".join(ok)
        valid.append(change)
    return valid, warnings


def validate_new(new: NewTicket, project: Optional[Project], cache: RepoCache) -> List[str]:
    """Problems that would stop ``new`` from being created as asked."""
    where = f"row {new.row}" if new.row else (new.title[:40] or "new issue")
    if "/" not in new.repo:
        return [f"{where}: repository must be owner/name, not '{new.repo}'"]
    problems = [] if new.title.strip() else [f"{where}: no title"]
    try:
        _, bad = cache.resolve_labels(new.repo, new.labels)
        if bad:
            problems.append(f"{where}: no such label: {', '.join(bad)}")
        bad = [a for a in new.assignees if not cache.assignable(new.repo, a)]
        if bad:
            problems.append(f"{where}: cannot be assigned: {', '.join(bad)}")
    except GitHubError as exc:
        problems.append(f"{where}: repository {new.repo} not reachable: {exc}")
    for name, raw in new.fields.items():
        if project is None:
            problems.append(f"{where}: field '{name}' needs a project")
            continue
        try:
            parse_field_value(project.field(name), raw)
        except ConfigError as exc:
            problems.append(f"{where}: {exc}")
    return problems


def _ensure_item(client: GitHubClient, project: Project, ticket: Ticket) -> str:
    """Add the issue to the project when it is not in it yet; return the item id."""
    if ticket.item_id:
        return ticket.item_id
    data = client.graphql("mutation($p: ID!, $c: ID!) { addProjectV2ItemById(input: {projectId: $p, contentId: $c}) "
                          "{ item { id } } }", {"p": project.id, "c": ticket.node_id}, write=True)
    ticket.item_id = data["addProjectV2ItemById"]["item"]["id"]
    return ticket.item_id


def set_project_field(client: GitHubClient, project: Project, ticket: Ticket, name: str,
                      value: Optional[Dict[str, Any]]) -> None:
    """Write one project field of one issue; ``None`` clears it."""
    project_field = project.field(name)
    item_id = _ensure_item(client, project, ticket)
    if value is None:
        client.graphql("mutation($p: ID!, $i: ID!, $f: ID!) { clearProjectV2ItemFieldValue(input: "
                       "{projectId: $p, itemId: $i, fieldId: $f}) { projectV2Item { id } } }",
                       {"p": project.id, "i": item_id, "f": project_field.id}, write=True)
    else:
        client.graphql("mutation($p: ID!, $i: ID!, $f: ID!, $v: ProjectV2FieldValue!) { updateProjectV2ItemFieldValue("
                       "input: {projectId: $p, itemId: $i, fieldId: $f, value: $v}) { projectV2Item { id } } }",
                       {"p": project.id, "i": item_id, "f": project_field.id, "v": value}, write=True)


def apply_change(client: GitHubClient, project: Optional[Project], change: Change) -> None:
    """Carry out one change."""
    t = change.ticket
    issue = f"/repos/{t.repo}/issues/{t.number}"
    if change.action == "field":
        if project is None:
            raise ConfigError("A project field needs a project.")
        set_project_field(client, project, t, change.field_name or "", change.value)
    elif change.action == "title" and t.kind == "draft":
        client.graphql("mutation($d: ID!, $t: String!) { updateProjectV2DraftIssue(input: {draftIssueId: $d, "
                       "title: $t}) { draftIssue { id } } }", {"d": t.node_id, "t": change.value}, write=True)
    elif change.action == "title":
        client.rest("PATCH", issue, {"title": change.value})
    elif change.action == "state":
        if t.kind == "pr":                 # pull requests take no state_reason
            body: Dict[str, Any] = {"state": "open" if change.value == "open" else "closed"}
        elif change.value == "open":
            body = {"state": "open", "state_reason": "reopened"}
        else:
            body = {"state": "closed", "state_reason": "not_planned" if change.value == "not_planned" else "completed"}
        client.rest("PATCH", issue, body)
    elif change.action == "add_assignees":
        client.rest("POST", f"{issue}/assignees", {"assignees": change.value})
    elif change.action == "remove_assignees":
        client.rest("DELETE", f"{issue}/assignees", {"assignees": change.value})
    elif change.action == "add_labels":
        client.rest("POST", f"{issue}/labels", {"labels": change.value})
    elif change.action == "remove_labels":
        for name in change.value:
            try:
                client.rest("DELETE", f"{issue}/labels/{urllib.parse.quote(name, safe='')}")
            except GitHubError as exc:
                if exc.status != 404:          # already gone is not a failure
                    raise
    else:
        raise ConfigError(f"Unknown action {change.action}")


def create_issue(client: GitHubClient, project: Optional[Project], new: NewTicket,
                 cache: RepoCache) -> Dict[str, Any]:
    """Create the issue, add it to the project and fill its fields."""
    labels, _ = cache.resolve_labels(new.repo, new.labels)
    payload: Dict[str, Any] = {"title": new.title.strip(), "body": new.body or ""}
    if new.assignees:
        payload["assignees"] = new.assignees
    if labels:
        payload["labels"] = labels
    try:
        created = client.rest("POST", f"/repos/{new.repo}/issues", payload)
    except GitHubError as exc:
        return {"ok": False, "title": new.title, "error": str(exc), "row": new.row}
    ticket = Ticket(created["node_id"], new.repo, created["number"], created["title"], created["html_url"], "open")
    result = {"ok": True, "ticket": ticket.key, "title": new.title, "url": ticket.url, "row": new.row}
    if project is not None:
        try:
            _ensure_item(client, project, ticket)
            for name, raw in new.fields.items():
                value, _ = parse_field_value(project.field(name), raw)
                if value is not None:
                    set_project_field(client, project, ticket, name, value)
        except (GitHubError, ConfigError) as exc:
            result.update(ok=False, error=f"created, but the project fields failed: {exc}")
    return result


# --------------------------------------------------------------------------- plans

@dataclass
class Plan:
    """Changes and new issues that were shown and wait for approval."""

    org: str
    project: Optional[Project]
    changes: List[Change]
    creates: List[NewTicket]
    warnings: List[str]
    sheet: Optional[str] = None          # the Excel file a sheet plan came from
    created_at: float = field(default_factory=time.time)
    deletes: List[Dict[str, Any]] = field(default_factory=list)   # projects to delete

    def summary(self, plan_id: str) -> Dict[str, Any]:
        """What a tool answers with: the plan in full, and what to do next."""
        out: Dict[str, Any] = {
            "plan_id": plan_id if (self.changes or self.creates or self.deletes) else None,
            "project": f"#{self.project.number} {self.project.title}" if self.project else None,
            "change_count": len(self.changes),
            "ticket_count": len({c.ticket.node_id for c in self.changes}),
            "changes": [c.as_dict() for c in self.changes],
            "creates": [n.as_dict() for n in self.creates],
            "warnings": self.warnings,
        }
        if self.deletes:
            out["delete_projects"] = [{k: v for k, v in d.items() if k != "id"} for d in self.deletes]
        out["next"] = ("Show this plan to the user. Only after they approve it, call github_tickets_apply "
                       "with this plan_id." if out["plan_id"] else "Nothing to change.")
        if self.deletes:
            out["next"] += (" Deleting a project cannot be undone: name the project when you ask, and apply with "
                            "confirm_delete=true only after the user explicitly asked for the deletion.")
        return out


PLANS: Dict[str, Plan] = {}


def store_plan(plan: Plan) -> str:
    """Keep a plan for :func:`apply_plan`; returns its id."""
    now = time.time()
    for stale in [k for k, p in PLANS.items() if now - p.created_at > PLAN_TTL_SECONDS]:
        del PLANS[stale]
    plan_id = secrets.token_hex(4)
    PLANS[plan_id] = plan
    return plan_id


def resolve_org(org: Optional[str]) -> str:
    """The organisation from the argument or ``GITHUB_TICKETS_ORG``.

    Raises:
        ConfigError: neither is set.
    """
    value = (org or os.getenv("GITHUB_TICKETS_ORG") or "").strip()
    if not value:
        raise ConfigError("No organisation: pass org, or set GITHUB_TICKETS_ORG.")
    return value


def resolve_project(client: GitHubClient, org: str, number: Optional[int], use_project: bool = True) -> Optional[Project]:
    """The project from the argument, ``GITHUB_TICKETS_PROJECT``, or the only open one."""
    if not use_project:
        return None
    if number is None and os.getenv("GITHUB_TICKETS_PROJECT"):
        number = int(os.environ["GITHUB_TICKETS_PROJECT"])
    if number is None:
        open_projects = [p for p in list_projects(client, org) if not p["closed"]]
        if len(open_projects) != 1:
            names = ", ".join(f"#{p['number']} {p['title']}" for p in open_projects) or "none"
            raise ConfigError(f"Choose a project (open projects: {names}), or set GITHUB_TICKETS_PROJECT.")
        number = open_projects[0]["number"]
    return load_project(client, org, int(number))


def _client(client: Optional[GitHubClient]) -> GitHubClient:
    """The given client or a new one."""
    return client or GitHubClient()


def projects(org: Optional[str] = None, project: Optional[int] = None,
             client: Optional[GitHubClient] = None) -> Dict[str, Any]:
    """The organisation's projects (with item counts and last update), or one project's writable fields."""
    gh, org = _client(client), resolve_org(org)
    if project is not None:
        return load_project(gh, org, project).describe()
    return {"org": org, "projects": list_projects(gh, org)}


def check_scope(scope: Optional[str]) -> str:
    """``issues`` (default) or ``project``.

    Raises:
        ConfigError: anything else.
    """
    value = (scope or "issues").strip().lower()
    if value not in SCOPES:
        raise ConfigError(f"scope takes issues or project, not '{scope}'.")
    return value


def find_tickets(client: GitHubClient, org: str, project: Optional[Project], query: str, scope: str = "issues",
                 archived: str = "exclude", in_project: bool = False, limit: Optional[int] = SEARCH_LIMIT,
                 where: Optional[Dict[str, Any]] = None) -> Tuple[List[Ticket], str]:
    """The tickets a search finds, filtered by ``where``; and a line saying what was searched.

    ``scope="issues"``: a GitHub issue search (at most 1000). ``scope="project"``:
    the board's items, filtered on GitHub with the board's own syntax.
    """
    scope = check_scope(scope)
    if scope == "project":
        if project is None:
            raise ConfigError("scope=project needs a project.")
        found = project_items(client, org, project.number, query, archived, None if where else limit)
        said = f"project #{project.number} items: {query.strip() or '(all)'}"
        if archived != "exclude":
            said += f" (archived: {archived})"
    else:
        said = build_query(query, org, project.number if project else None, in_project)
        found = search_tickets(client, said, project.number if project else None,
                               SEARCH_LIMIT if (where or limit is None) else limit)
    tickets = filter_tickets(found, where, project)
    said += "".join(f" where {k}={v}" for k, v in (where or {}).items())
    return (tickets if limit is None else tickets[:limit]), said


def _needs_project(scope: str, where: Optional[Dict[str, Any]], *more: Any) -> bool:
    """Whether a call has to load the project."""
    return check_scope(scope) == "project" or bool(where) or any(bool(m) for m in more)


def list_tickets(query: str = "is:open", org: Optional[str] = None, project: Optional[int] = None,
                 use_project: bool = True, in_project: bool = False, limit: int = 200,
                 client: Optional[GitHubClient] = None, where: Optional[Dict[str, Any]] = None,
                 scope: str = "issues", archived: str = "exclude") -> Dict[str, Any]:
    """Tickets matching a search (and ``where``), with their project fields."""
    gh, org = _client(client), resolve_org(org)
    proj = resolve_project(gh, org, project, _needs_project(scope, where, use_project))
    tickets, said = find_tickets(gh, org, proj, query, scope, archived, in_project, limit, where)
    return {"query": said, "project": f"#{proj.number} {proj.title}" if proj else None,
            "count": len(tickets), "tickets": [t.as_dict() for t in tickets]}


def summarize(query: str = "", org: Optional[str] = None, project: Optional[int] = None,
              group_by: Any = None, sum_fields: Any = None, scope: str = "project", archived: str = "exclude",
              in_project: bool = False, client: Optional[GitHubClient] = None,
              where: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Count tickets, and sum number fields, grouped by fields or built-in keys. Read-only."""
    gh, org = _client(client), resolve_org(org)
    proj = resolve_project(gh, org, project, True)
    tickets, said = find_tickets(gh, org, proj, query, scope, archived, in_project, None, where)
    out = summarize_tickets(tickets, proj, split_list(group_by), split_list(sum_fields))
    return {"query": said, "project": f"#{proj.number} {proj.title}" if proj else None, **out}


def plan_bulk(query: str, org: Optional[str] = None, project: Optional[int] = None,
              set_fields: Optional[Dict[str, Any]] = None, add_assignees: Any = None, remove_assignees: Any = None,
              add_labels: Any = None, remove_labels: Any = None, state: Optional[str] = None,
              in_project: bool = False, limit: Optional[int] = None,
              client: Optional[GitHubClient] = None, where: Optional[Dict[str, Any]] = None,
              scope: str = "issues", archived: str = "exclude") -> Dict[str, Any]:
    """Plan one change for every ticket a search (and ``where``) finds. Changes nothing."""
    if not (query or "").strip() and not where:
        raise ConfigError("A bulk change needs a search query or a where filter, "
                          "so it cannot run on everything by accident.")
    gh, org = _client(client), resolve_org(org)
    proj = resolve_project(gh, org, project, _needs_project(scope, where, set_fields, project is not None, in_project))
    tickets, said = find_tickets(gh, org, proj, query, scope, archived, in_project, limit, where)
    changes, errors = plan_changes(tickets, proj, set_fields, split_list(add_assignees), split_list(remove_assignees),
                                   split_list(add_labels), split_list(remove_labels), state)
    if errors:
        raise ConfigError("; ".join(errors))
    changes, warnings = validate_changes(changes, RepoCache(gh))
    plan = Plan(org, proj, changes, [], warnings)
    summary = plan.summary(store_plan(plan))
    summary.update(query=said, matched=len(tickets))
    return summary


def plan_delete_project(number: int, org: Optional[str] = None,
                        client: Optional[GitHubClient] = None) -> Dict[str, Any]:
    """Plan deleting a whole project (board). Deletes nothing.

    The project is looked up by number here, so the plan holds its real id
    and the user sees its title and item counts before approving.

    Raises:
        ConfigError: no project with that number.
    """
    gh, org = _client(client), resolve_org(org)
    found = [p for p in list_projects(gh, org, with_ids=True) if p["number"] == int(number)]
    if not found:
        raise ConfigError(f"No project #{number} in {org}.")
    target = found[0]
    warnings = [f"Deletes project #{target['number']} '{target['title']}' with its views and field values for "
                f"{target['items']} item(s) and {target['archived_items']} archived item(s). Issues and pull "
                "requests stay in their repositories; draft items are lost. This cannot be undone."]
    plan = Plan(org, None, [], [], warnings, deletes=[target])
    return plan.summary(store_plan(plan))


def plan_create(tickets: Sequence[Dict[str, Any]], org: Optional[str] = None, project: Optional[int] = None,
                use_project: bool = True, client: Optional[GitHubClient] = None) -> Dict[str, Any]:
    """Plan new issues. Creates nothing.

    Each entry: ``repo`` (``name`` or ``owner/name``), ``title``, and optionally
    ``body``, ``assignees``, ``labels``, ``fields`` (project field -> value).
    """
    gh, org = _client(client), resolve_org(org)
    proj = resolve_project(gh, org, project, use_project)
    cache = RepoCache(gh)
    creates: List[NewTicket] = []
    warnings: List[str] = []
    for entry in tickets:
        repo = str(entry.get("repo", "")).strip()
        new = NewTicket(repo if "/" in repo else f"{org}/{repo}", str(entry.get("title", "")),
                        str(entry.get("body") or ""), split_list(entry.get("assignees")),
                        split_list(entry.get("labels")), dict(entry.get("fields") or {}))
        problems = validate_new(new, proj, cache)
        if problems:
            warnings.extend(problems)
        else:
            creates.append(new)
    plan = Plan(org, proj, [], creates, warnings)
    return plan.summary(store_plan(plan))


def apply_plan(plan_id: str, client: Optional[GitHubClient] = None, confirm_delete: bool = False) -> Dict[str, Any]:
    """Carry out a stored plan, exactly as it was shown. Failures do not stop the rest.

    A plan that deletes a project also needs ``confirm_delete=True``: the
    caller states that the user explicitly asked for that deletion. Without
    it nothing runs and the plan is kept, so it can be applied once confirmed.
    """
    plan = PLANS.get(plan_id)
    if plan is None:
        raise ConfigError(f"No plan '{plan_id}' (plans are kept for an hour and run once). Make the plan again.")
    if plan.deletes and not confirm_delete:
        names = ", ".join(f"#{d['number']} '{d['title']}'" for d in plan.deletes)
        raise ConfigError(f"This plan deletes project {names}, which cannot be undone. Apply it with "
                          "confirm_delete=true only after the user explicitly asked to delete that project.")
    PLANS.pop(plan_id, None)
    gh = _client(client)
    done, failed = [], []
    for change in plan.changes:
        try:
            apply_change(gh, plan.project, change)
            done.append(change.as_dict())
        except (GitHubError, ConfigError) as exc:
            failed.append({**change.as_dict(), "error": str(exc)})
            log.error("failed: %s -- %s", change.describe(), exc)
    created = []
    cache = RepoCache(gh)
    for new in plan.creates:
        result = create_issue(gh, plan.project, new, cache)
        (created if result["ok"] else failed).append(result)
    deleted = []
    for target in plan.deletes:
        try:
            gh.graphql("mutation($p: ID!) { deleteProjectV2(input: {projectId: $p}) { projectV2 { id } } }",
                       {"p": target["id"]}, write=True)
            deleted.append(f"#{target['number']} {target['title']}")
        except GitHubError as exc:
            failed.append({"project": f"#{target['number']} {target['title']}", "error": str(exc)})
    out: Dict[str, Any] = {"applied": len(done), "created": created, "failed": failed}
    if plan.deletes:
        out["deleted_projects"] = deleted
    if plan.sheet and plan.creates:
        from github_tickets_excel import write_results  # noqa: PLC0415 -- optional dependency
        rows = {r["row"]: r.get("url") or r.get("error", "") for r in [*created, *failed] if r.get("row")}
        out["sheet_saved"] = write_results(plan.sheet, rows)
    return out


# --------------------------------------------------------------------------- command line

def _print_plan(summary: Dict[str, Any]) -> None:
    """A plan, readable on a terminal."""
    if summary.get("matched") is not None:
        print(f"{summary['matched']} issue(s) match: {summary.get('query')}")
    if summary["change_count"] or not summary.get("delete_projects"):
        print(f"Planned: {summary['change_count']} change(s) on {summary['ticket_count']} issue(s)")
    for c in summary["changes"]:
        what = c.get("field") or c["action"]
        detail = c["names"] if "names" in c else f"{c['from'] or '-'} -> {c['to'] or '-'}"
        print(f"  {c['ticket']:<22} {what:<14} {detail}")
    if summary["creates"]:
        print(f"New issues: {len(summary['creates'])}")
        for n in summary["creates"]:
            extra = ", ".join(f"{k}={v}" for k, v in n["fields"].items())
            print(f"  NEW {n['repo']}: {n['title']}  @{','.join(n['assignees']) or '-'} "
                  f"[{', '.join(n['labels'])}] {extra}")
    for d in summary.get("delete_projects", []):
        print(f"DELETE PROJECT #{d['number']} {d['title']}  ({d['items']} items, {d['archived_items']} archived)  "
              f"{d['url']}")
    for w in summary["warnings"]:
        print(f"  ! {w}")


def _print_result(result: Dict[str, Any]) -> int:
    """The outcome of a plan; returns the number of failures."""
    for c in result["created"]:
        print(f"created {c['ticket']}: {c['title']} -- {c['url']}")
    print(f"Done: {result['applied']} change(s) applied, {len(result['created'])} issue(s) created, "
          f"{len(result['failed'])} failed.")
    for f in result["failed"]:
        print(f"  FAILED {f.get('ticket') or f.get('title') or f.get('project')}: {f.get('error')}")
    for name in result.get("deleted_projects", []):
        print(f"deleted project {name}")
    if result.get("sheet_saved"):
        print(f"New issue links written to {result['sheet_saved']}")
    return len(result["failed"])


def _run_plan(summary: Dict[str, Any], yes: bool, client: GitHubClient, confirm_delete: bool = False) -> int:
    """Print a plan, and apply it with ``--yes``. ``confirm_delete`` only for
    ``delete-project``, where the person typed the command and ``--yes`` themselves."""
    _print_plan(summary)
    if not summary["plan_id"]:
        return 0
    if not yes:
        print("\nDry run. Add --yes to apply.")
        return 0
    return 1 if _print_result(apply_plan(summary["plan_id"], client, confirm_delete)) else 0


def _print_summary(result: Dict[str, Any]) -> None:
    """A summary as a small table."""
    def numbers(bucket: Dict[str, Any]) -> str:
        parts = [f"{k}={format_number(v)}" for k, v in bucket.get("sums", {}).items()]
        parts += [f"{k} missing {v}" for k, v in bucket.get("missing", {}).items() if v]
        return "  ".join(parts)
    for row in result.get("groups", []):
        label = " / ".join(str(v) for v in row["group"].values())
        print(f"  {label[:50]:<50} {row['count']:>6}  {numbers(row)}")
    if result.get("groups_left_out"):
        print(f"  ... {result['groups_left_out']} more group(s)")
    print(f"  {'TOTAL':<50} {result['total']['count']:>6}  {numbers(result['total'])}")


def _assignments(items: Sequence[str]) -> Dict[str, str]:
    """``Name=Value`` pairs; an empty value clears the field."""
    out: Dict[str, str] = {}
    for item in items:
        if "=" not in item:
            raise ConfigError(f"--field takes Name=Value, not '{item}'")
        name, _, value = item.partition("=")
        out[name.strip()] = value.strip()
    return out


def build_parser() -> argparse.ArgumentParser:
    """The command line."""
    parser = argparse.ArgumentParser(
        prog="github_tickets.py", description="Bulk-manage GitHub issues and their project fields. "
        "Every writing command is a dry run until --yes.")
    parser.add_argument("--org", help="organisation (default: GITHUB_TICKETS_ORG)")
    parser.add_argument("--project", type=int, help="project number (default: GITHUB_TICKETS_PROJECT, "
                        "or the only open project)")
    parser.add_argument("--no-project", action="store_true", help="issues only, no project fields")
    parser.add_argument("-v", "--verbose", action="store_true")
    sub = parser.add_subparsers(dest="command", required=True)

    def search_options(p: argparse.ArgumentParser, default: str, scope: str = "issues",
                       limit: Optional[int] = SEARCH_LIMIT) -> None:
        p.add_argument("-q", "--query", default=default,
                       help="issues scope: GitHub search, e.g. 'repo:acme/web is:open label:bug assignee:@me'; "
                            "project scope: the board's filter, e.g. 'status:Done no:Actual'")
        p.add_argument("--scope", choices=SCOPES, default=scope,
                       help="issues: GitHub issue search (max 1000); project: the board's items, "
                            "incl. pull requests and drafts")
        p.add_argument("--archived", choices=list(ARCHIVED_STATES), default="exclude",
                       help="project scope: archived items too (include) or only them (only)")
        p.add_argument("--in-project", action="store_true", help="issues scope: only issues in the project")
        p.add_argument("-w", "--where", action="append", default=[], metavar="NAME=VALUE",
                       help="filter on a project field or state/type/repo/assignee/label/archived/title: "
                            "Status=Done, Actual= (empty), Actual=* (not empty), Status=!Done, Actual=>3, "
                            "Status=Todo|Done")
        p.add_argument("--limit", type=int, default=limit)

    sub.add_parser("projects", help="the organisation's projects, with item counts and last update")
    sub.add_parser("fields", help="the project's writable fields and their values")
    search_options(sub.add_parser("list", help="list issues"), "is:open")
    p = sub.add_parser("export", help="export issues to an Excel workbook for editing")
    search_options(p, "is:open")
    p.add_argument("-o", "--out", default=f"tickets_{date.today().isoformat()}.xlsx")
    p = sub.add_parser("apply", help="apply the edits and new rows of an exported workbook")
    p.add_argument("file")
    p.add_argument("--force", action="store_true", help="overwrite values someone changed on GitHub since export")
    p.add_argument("-y", "--yes", action="store_true")
    p = sub.add_parser("summary", help="count tickets and sum number fields, grouped")
    search_options(p, "", scope="project", limit=None)
    p.add_argument("-g", "--group-by", action="append", default=[], metavar="KEY",
                   help="a project field or state/type/repo/assignee/label/archived; repeatable")
    p.add_argument("-s", "--sum", action="append", default=[], metavar="FIELD", help="a number field to sum")
    p = sub.add_parser("set", help="change every ticket a search finds")
    search_options(p, "", limit=None)
    p.add_argument("-f", "--field", action="append", default=[], metavar="NAME=VALUE",
                   help="project field; empty value clears; iterations take @current/@next/@prev")
    for option in ("--add-assignee", "--remove-assignee", "--add-label", "--remove-label"):
        p.add_argument(option, action="append", default=[])
    state = p.add_mutually_exclusive_group()
    state.add_argument("--close", dest="state", action="store_const", const="closed")
    state.add_argument("--not-planned", dest="state", action="store_const", const="not_planned")
    state.add_argument("--reopen", dest="state", action="store_const", const="open")
    p.add_argument("-y", "--yes", action="store_true")
    p = sub.add_parser("create", help="create an issue in the project")
    p.add_argument("--repo", required=True, help="name or owner/name")
    p.add_argument("--title", required=True)
    p.add_argument("--body", default="")
    p.add_argument("--assignee", action="append", default=[])
    p.add_argument("--label", action="append", default=[])
    p.add_argument("-f", "--field", action="append", default=[], metavar="NAME=VALUE")
    p.add_argument("-y", "--yes", action="store_true")
    p = sub.add_parser("delete-project", help="delete a whole project (board); cannot be undone")
    p.add_argument("number", type=int)
    p.add_argument("-y", "--yes", action="store_true")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    """Command line entry point."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
        except (AttributeError, ValueError):
            pass
    args = build_parser().parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.WARNING, format="%(levelname)s %(message)s")
    try:
        gh = GitHubClient()
        if args.command == "projects":
            for p in projects(args.org, client=gh)["projects"]:
                print(f"#{p['number']:<4} {p['title']}{' (closed)' if p['closed'] else ''}  {p['items']} items, "
                      f"{p['archived_items']} archived, updated {p['updated']}  {p['url']}"
                      + (f"\n      {p['description']}" if p["description"] else ""))
            return 0
        org = resolve_org(args.org)
        if args.command == "fields":
            proj = resolve_project(gh, org, args.project)
            assert proj is not None
            info = proj.describe()
            print(f"#{info['number']} {info['title']}  {info['url']}")
            for f in info["fields"]:
                print(f"{f['name']}  [{f['type']}]")
                if "options" in f:
                    print("    " + (" | ".join(f["options"]) or "(no options)"))
                for it in f.get("iterations", []):
                    print(f"    {it['title']:<20} {it['start']} - {it['end']}{'  <- @current' if it['current'] else ''}")
            return 0
        if args.command == "list":
            result = list_tickets(args.query, org, args.project, not args.no_project, args.in_project,
                                  args.limit or SEARCH_LIMIT, gh, _assignments(args.where), args.scope, args.archived)
            for t in result["tickets"]:
                extra = "  ".join(f"{k}={v}" for k, v in list(t["fields"].items())[:4])
                print(f"{t['ticket']:<22} {t['state']:<11} {t['title'][:60]:<60}  "
                      f"@{','.join(t['assignees']) or '-'}  {extra}")
            print(f"\n{result['count']} issue(s)")
            return 0
        if args.command == "export":
            from github_tickets_excel import export_sheet  # noqa: PLC0415
            result = export_sheet(args.out, args.query, org, args.project, not args.no_project, args.in_project,
                                  args.limit, gh, _assignments(args.where), args.scope, args.archived)
            print(f"Exported {result['count']} issue(s) to {result['path']}. Edit it, then: apply {result['path']}")
            return 0
        if args.command == "apply":
            from github_tickets_excel import plan_sheet  # noqa: PLC0415
            return _run_plan(plan_sheet(args.file, args.force, gh), args.yes, gh)
        if args.command == "summary":
            result = summarize(args.query, org, args.project, args.group_by, args.sum, args.scope, args.archived,
                               args.in_project, gh, _assignments(args.where))
            print(f"{result['project']}  {result['query']}")
            _print_summary(result)
            return 0
        if args.command == "set":
            summary = plan_bulk(args.query, org, args.project if not args.no_project else None,
                                _assignments(args.field), args.add_assignee, args.remove_assignee,
                                args.add_label, args.remove_label, args.state, args.in_project, args.limit, gh,
                                _assignments(args.where), args.scope, args.archived)
            return _run_plan(summary, args.yes, gh)
        if args.command == "delete-project":
            return _run_plan(plan_delete_project(args.number, org, gh), args.yes, gh, confirm_delete=args.yes)
        if args.command == "create":
            entry = {"repo": args.repo, "title": args.title, "body": args.body, "assignees": args.assignee,
                     "labels": args.label, "fields": _assignments(args.field)}
            return _run_plan(plan_create([entry], org, args.project, not args.no_project, gh), args.yes, gh)
    except (GitHubError, ConfigError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 2


if __name__ == "__main__":
    # github_tickets_excel imports this module by name; without this alias it
    # would load a second copy with its own PLANS, and a sheet plan made there
    # could not be applied here.
    sys.modules.setdefault("github_tickets", sys.modules[__name__])
    sys.exit(main())
