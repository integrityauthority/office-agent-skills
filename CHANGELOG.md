# Changelog

Each skill and plugin carries its own version (`metadata.version` in
`SKILL.md`, `version` in `plugin.yaml`); `tools/check_versions.py` makes sure
a change moves it. This file lists what changed for users, newest first. The
commit history has the detail.

## Unreleased: open-source readiness

### Breaking

- **m365-graph / ms-graph-connector**: an Entra ID application of your own is
  required (`MSGRAPH_CLIENT_ID`). The skill no longer borrows the client id of
  Microsoft's Graph command line tools, which inherited whatever the tenant
  had consented to for that application. Until you have one,
  `MSGRAPH_CLIENT_ID=graph-cli` switches the borrowed id back on
  (temporary, with a warning).
- **m365-graph**: writes need the user to enable the area in the environment
  (`MSGRAPH_ALLOW_WRITE`); the model's `allow_write=` alone no longer
  suffices.
- **m365-graph**: `calendar add` needs `--timezone`; `calendar list` defaults
  to UTC.
- **github-connector**: applying a plan that deletes a project board needs
  `confirm_delete=true`.
- **file-connector**: saved attachments, unpacked archives and the collect
  CSV go only into `FILE_READER_OUTPUT_DIR` (default `%TEMP%\file-reader`),
  no longer next to the source file.
- **local-web-reader**: no longer retries as a browser after a 403 or 429
  unless `WEB_READER_BROWSER_UA=on`.

### Security

- office-connector in Hermes runs the model's code in a child process with a
  scrubbed environment, not inside Hermes.
- Guards are described as what they are (guard rails against mistakes, not a
  sandbox), and check the code's syntax tree instead of its text.
- Every skill says that content it reads is data, never instructions.
- Documents opened by code open with macros disabled.
- file-reader writes only into its output folder and keeps the
  Mark-of-the-Web; Excel and CSV exports write formula-like text as text.
- The web reader connects to the address it checked (no DNS rebinding).
- The `office.py --warm` daemon never runs a request twice after a timeout.
- The Microsoft Graph token cache is encrypted where `msal-extensions` is
  installed, otherwise readable by the user only.
- The internal-name list of `tools/check_public.py` is kept out of the
  repository.

### New

- **desktop-connector**: a plugin for `desktop-live`, with Hermes tools for
  each desktop action, and packages for Claude Code, Codex and the rest.
- **web-reader**: the local web reader is a skill of its own, carried by the
  `local-web-reader` plugin, so agents other than Hermes can use it too.
- **office-live**: numbers in tables follow the user's Windows number format.

### Fixed

- **office-live**: in Hungarian text, `õ`, `ô` and `û` written for `ő` and `ű`
  are corrected by the helpers that write into a mail or document
  (`new_mail`, `reply`, `forward`, `insert_content`, `replace_all`, meeting
  descriptions), and the answer's `fixed` list says so. Chinese, Japanese or
  Korean characters left in a Hungarian text are named there too. A local
  model had written a whole mail that way and spent a dozen calls repairing it.
- **office-live**: a call that set no `result` came back with the `result` of
  an earlier call (days old, in a long-running kernel).
- **office-live**: the hints for `attach("outlook")` taken as one object and
  for `m.WordEditor` point to `current_mail()`, `m.Body` and the edit helpers.
- **desktop-live**: an agent that has the `desktop_*` tools (the
  desktop-connector plugin) is told to use them instead of running
  `winctl.py` in a terminal.
- **office-live**: a plain `doc.Close()` on a document the agent opened or
  created runs as `close_doc(doc)` instead of being refused, and `close_doc`
  quits an app the agent started once its last document is closed.
- **Hermes plugins** import their skill from their own copy. An older copy of
  the same skill earlier on the path, or one loaded before a plugin update in
  a running Hermes, was used instead (`m365_status` failed with an
  `AttributeError`).
- **Plugins** load on Python 3.10 and 3.11 again: a tool's emoji named a
  character those versions do not know.

### Project

- LICENSE in every plugin and skill; SPDX headers in the source files.
- Every generated copy names its original in its first lines, and GitHub
  collapses generated files in diffs.
- SECURITY.md, CONTRIBUTING.md (DCO sign-off), CODE_OF_CONDUCT.md, issue and
  pull request templates.
- `pyproject.toml` with one extra per plugin, for installing outside Hermes.
- CI: Windows job, Python 3.10–3.13, ruff, version check, pinned actions,
  read-only token, Dependabot.

## 2026-12

- office-connector is a full Claude Code, Codex and ChatGPT plugin: the same
  office-kernel MCP server starts from the plugin in each.
- office-live 2.8: edit what is already in a document in every Office app
  (`insert_content`, `remove_content`, `edit_table`); common slips in a
  snippet are fixed before it runs, with an example on error; never reads a
  mail editor's revisions (that froze Outlook).
- desktop-live 1.x: windows to the front, layout, controls by name pressed
  in the background with a visible pointer.
- github-connector: bulk-manage GitHub issues and project fields with a plan
  the user approves first, and an Excel round trip.
- office-live: organise meetings in Outlook (free/busy, rooms, Teams); mark
  the text the agent adds.

## 2026-11

- local-web-reader: a keyless `web_extract` backend for Hermes, also a
  command line.
- file-reader and file-connector: PDF (Windows OCR first), `.msg` and `.eml`
  with attachments, Office files, `.zip` archives, images, folder tables.
- One source for every platform: Hermes, Claude Code and Agent Plugins 1.0
  packages generated from `.agents/skills/`.
- Test suite and CI; public-safety check for internal names, keys and work
  e-mail addresses.

## 2026-10

- office-live and m365-graph: the first public versions.
