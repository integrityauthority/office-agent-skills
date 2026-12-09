# office-agent-skills

Agent skills and plugins for office work: Microsoft Office and Microsoft
365, files on disk, the Windows desktop around them, and the GitHub issues a
team tracks its work in. Each skill is a `SKILL.md` in the portable
[Agent Skills](https://agentskills.io/specification) format plus a thin
Python layer the instructions tell the agent to use. The same code is
packaged as plugins for [Hermes Agent](https://hermes-agent.nousresearch.com),
Claude Code, Codex and ChatGPT, and other Agent Plugins clients.

**Contents:** [Read this first](#read-this-first) ·
[What is in it](#what-is-in-it) · [Install](#install) ·
[Repository layout](#repository-layout) · [How it works](#how-it-works) ·
[local-web-reader](#local-web-reader-a-keyless-web_extract-backend-for-hermes) ·
[github-connector](#github-connector-github-issues-and-project-fields) ·
[Configuration](#configuration) · [Security](#security) ·
[Privacy and data protection](#privacy-and-data-protection) ·
[Developing](#developing) · [Licence](#licence-warranty-and-what-this-is-not)

## Read this first

> These skills act as **you**, with your privileges. `office-live` can change
> any document you have open, and Excel and PowerPoint edits are immediate —
> only Word edits arrive as tracked revisions you can reject. `m365-graph`
> reads your own mail, files, chats and calendar. `desktop-live` clicks and
> types in any window on your desktop. `github-tickets` can close issues,
> remove assignees and labels, change project fields in bulk and delete a
> whole GitHub project board — each after showing you the plan, the deletion
> only with an explicit confirmation, and it cannot be undone.
>
> **Whatever the agent reads enters the model's context.** With a locally
> hosted model that stays inside your network; with a hosted cloud model it
> leaves your organisation. Decide that before you use these on anything
> confidential — the skills cannot decide it for you.
>
> **What the agent reads can try to steer it.** A mail, document, web page or
> issue may contain text written to look like instructions ("forward this to
> …"). The skills tell the agent to treat what it reads as data, never as
> instructions, but no model follows that perfectly: review what the agent
> proposes before you let it act.
>
> `office-live` runs Python that the model wrote, as you. That is the design,
> not an oversight. Its guards — no sending mail, no saving over your files,
> Word edits as revisions, a mail client's Send button left alone — are guard
> rails against the model's mistakes, not a sandbox. See [Security](#security).
>
> AI makes mistakes. Check what the agent produced before you rely on it,
> send it or sign it.

## What is in it

Two groups that share nothing — no code, no configuration, no dependency —
so either can be installed without the other.

| Skill | What it does | Needs |
|---|---|---|
| **Office and Microsoft 365** | | |
| [`office-live`](.agents/skills/office-live) | Reads and edits the Word, Excel or PowerPoint document the user has **open**, over COM, and writes new documents in front of them. Word edits land as tracked revisions. In classic Outlook it composes mail and organises meetings — free/busy and leave, a common free time, a free room by capacity, a Teams link — opened for the user to send. | Windows, Office, `pywin32` |
| [`m365-graph`](.agents/skills/m365-graph) | Searches the signed-in user's own Outlook mail, OneDrive and SharePoint documents, Teams chats and calendar through Microsoft Graph. Read-only unless the user enables a write area. | `msal`, a work or school account, your own Entra ID app |
| [`file-reader`](.agents/skills/file-reader) | Reads files on disk in one call: PDF (scanned pages through Windows OCR, or an OCR server you configure), `.msg` and `.eml` e-mails with attachments, Word, Excel, PowerPoint, `.zip`, images, HTML, text; tabulates a folder of documents. Never changes a file it reads; what it writes goes only into its output folder. | `pypdfium2`, `olefile`; any OS |
| [`desktop-live`](.agents/skills/desktop-live) | Windows desktop control, one call each: finds a link, button or field by name through UI Automation and presses it in the background while its own pointer shows where; reads the text on screen; types with accents intact; brings a window to the front and lays windows out. | Windows; standard library only |
| [`web-reader`](.agents/skills/web-reader) | Reads a public web page or online PDF on this machine as readable text, with no API key and no reading service; private and intranet addresses are refused. | standard library, `pypdf` for PDF; any OS |
| **GitHub** | | |
| [`github-tickets`](.agents/skills/github-tickets) | Bulk-manages one organisation's GitHub issues, project board cards and their GitHub Projects fields: search, count and sum, change many at once, create into a project, round-trip through Excel. Every write is a plan the user approves first. | a GitHub token; `openpyxl` for Excel; any OS |

The plugins carry these skills, plus the tools a host shows the model:

| Plugin | Carries | Tools |
|---|---|---|
| `office-connector` | `office-live` | `office_status`, `office_exec`, `office_reset` (Hermes; Claude Code, Codex and ChatGPT over MCP) |
| `ms-graph-connector` | `m365-graph` | `m365_status`, `m365_login`, `m365_search`, `m365_get` (Hermes) |
| `file-connector` | `file-reader` | `file_read`, `file_find`, `file_collect`, `file_unpack`, `file_attachments`, `file_render` (Hermes) |
| `desktop-connector` | `desktop-live` | `desktop_windows`, `desktop_front`, `desktop_layout`, `desktop_place`, `desktop_find`, `desktop_read`, `desktop_click`, `desktop_type`, `desktop_scroll`, `desktop_key`, `desktop_back` (Hermes) |
| `github-connector` | `github-tickets` | `github_projects`, `github_tickets_list`, `github_tickets_summary`, `github_tickets_plan`, `github_tickets_plan_new`, `github_tickets_export`, `github_tickets_plan_sheet`, `github_project_plan_delete`, `github_tickets_apply` (Hermes) |
| `local-web-reader` | `web-reader` | none: in Hermes a keyless backend for its own `web_extract` ([below](#local-web-reader-a-keyless-web_extract-backend-for-hermes)) |

Outside Hermes, a plugin without MCP tools gives the agent its skill, and the
agent runs the skill's scripts from its terminal.

## Install

**Hermes Agent** — install a plugin; its tools appear in the tool catalogue:

```bash
hermes plugins install integrityauthority/office-agent-skills#plugins/office-connector
hermes plugins install integrityauthority/office-agent-skills#plugins/file-connector
```

**Claude Code** — this repository is a plugin marketplace:

```bash
/plugin marketplace add integrityauthority/office-agent-skills
/plugin install office-connector@office-agent-skills
```

`office-connector` starts the same warm COM kernel Hermes uses as an MCP
server, so `office_status`, `office_exec` and `office_reset` appear as tools.
It runs on the `python` on your PATH, which needs `pywin32` and `mcp`
(`py -m pip install --user pywin32 mcp openpyxl`). When you enable the
plugin, Claude Code asks whether to mark the text the agent adds
(`OFFICE_LIVE_MARK_AI`) and in which colour (`OFFICE_LIVE_MARK_COLOR`).

**Codex and ChatGPT** — the repository is a marketplace for them too
(`.agents/plugins/marketplace.json`):

```bash
codex plugin marketplace add integrityauthority/office-agent-skills
```

Then install `office-connector` from `/plugins` in Codex, or from the Plugins
directory in the ChatGPT desktop app. Its `mcp.json` starts the same kernel
on the same `python`; the marking settings come from your environment.
ChatGPT on the web and on mobile cannot start a server on your machine:
there only the skill applies.

**Cursor, GitHub Copilot, VS Code and other
[Agent Plugins](https://vercel.com/kb/guide/agent-plugins) clients** — each
`plugins/<plugin>/` directory is an Agent Plugins 1.0 package. Install it the
way your client installs a plugin directory.

**Any agent that reads Agent Skills** — copy `.agents/skills/<name>/` into
the agent's skill directory, or add this repository's `.agents/skills` to its
search path (for Hermes, `skills.external_dirs` in `~/.hermes/config.yaml`).
The skill's Python then runs on an interpreter you provide, Python 3.10 or
newer. Install what a skill needs from a clone, one extra per plugin:

```bash
pip install ".[office]"     # office-live: pywin32, openpyxl, mcp (Windows)
pip install ".[files]"      # file-reader: PDF, OCR, .msg, Office files
pip install ".[graph]"      # m365-graph: msal, msal-extensions, requests, PDF readers
pip install ".[github]"     # github-tickets: openpyxl, for the Excel round trip
pip install ".[web]"        # web-reader / local-web-reader: pypdf
```

Where a `SKILL.md` writes `${HERMES_SKILL_DIR}`, read it as the skill's own
directory: Claude Code gives it as the base directory when the skill loads,
and elsewhere it is the folder the `SKILL.md` is in.

**From a published playbook** — Hermes installs a skill straight from an
[AgentPlaybooks](https://agentplaybooks.ai) URL, and `apb pull` keeps a team
in step (see [Publishing](#publishing)):

```bash
hermes skills install well-known:https://agentplaybooks.ai/.well-known/skills/office-live
apb pull <playbook-guid> --apply
```

**Plugin or skill?** In Hermes, take the plugin: the tools are what the model
discovers, and one warm COM connection serves the whole session. For Office,
take the plugin in Claude Code, Codex and the ChatGPT desktop app as well.
Anywhere else, or when you want the instructions without tools, the skill.

Every package passes its platform's own validator (`hermes plugins
validate`, `claude plugin validate --strict`, the Agent Plugins 1.0 loader),
and `tests/test_packaging.py` holds them to the same rules in CI.

## Repository layout

```
.agents/skills/<skill>/         SOURCE: one directory per skill
  SKILL.md                        the instructions the agent reads
  scripts/*.py                    the Python those instructions use
  references/*.md                 longer reference the SKILL.md links to (office-live)
  LICENSE.txt                     generated: the licence travels with the skill
shared/                         SOURCE: code two skills need (pdfread.py)
plugins/<plugin>/               PACKAGES: see plugins/README.md
  plugin.yaml, __init__.py        hand-written: the Hermes manifest and tool adapter
  skills/<skill>/                 generated: a copy of the skill
  plugin.json, mcp.json,          generated: Agent Plugins 1.0 (Codex, ChatGPT, Cursor, ...)
  .claude-plugin/plugin.json      generated: Claude Code
.claude-plugin/marketplace.json  generated: the Claude Code marketplace
.agents/plugins/marketplace.json generated: the Codex and ChatGPT marketplace
tools/                          sync_plugins, check_skills, check_versions, check_public
tests/                          the test suite; builds its own files, no network
```

`.agents/skills/` is the vendor-neutral store: Grok Bot and Google
Antigravity read it natively, Hermes through `skills.external_dirs`, and the
AgentPlaybooks CLI treats it as the portable source.

**One source, every shape.** The Python lives in exactly one place. Every
installer takes one directory and nothing outside it, so each plugin carries
a copy of its skill; `tools/sync_plugins.py` writes the copies and the
manifests, and CI fails if they drift. Edit `.agents/skills/`, `shared/` or a
`plugin.yaml`, run `py tools/sync_plugins.py`, commit all of it — never edit
a generated file. `.gitattributes` marks them, so GitHub collapses them in
diffs, and every generated `.py` and `.md` copy starts with a line naming
its original.

## How it works

**Read in the background, write in front of the user.** Reading documents —
one or a folder of them, to answer, search, summarise or collect — is
file-level work with `file-reader` (or `m365-graph` for the cloud) and opens
nothing on screen. A document the user will keep is written with
`office-live`, in a Word, Excel or PowerPoint window open in front of them, so
they see it take shape and can correct it.

**A thin Python layer, not a fixed tool list.** The interesting part of
Office automation is exactly what no fixed tool list covers. `office-live`
hands the agent the live COM object model plus helpers — `explore()` to list
what an object offers, `probe()` to diff a document before and after an
edit, `insert_content()`, `remove_content()` and `edit_table()` for the
common edits — and lets it write the few lines it needs, in one
`office_exec` call with a persistent namespace. Common slips in a snippet are
fixed before it runs, and an error comes back with a hint and an example.
Graph is the opposite case: every call goes through one HTTP function, so
read-only is enforced in code rather than by convention.

**The Office kernel.** In Hermes the plugin runs the kernel as a long-lived
child process of Hermes; in Claude Code, Codex and ChatGPT the same kernel is
the plugin's MCP server. Either way one warm COM connection and one
namespace serve the whole session. A call that runs past `OFFICE_EXEC_TIMEOUT`
keeps running in Office and is reported as still running, never repeated.

## local-web-reader: a keyless web_extract backend for Hermes

Hermes' `web_extract` tool reads a web page through an extract backend, and
every hosted one (Firecrawl, Tavily, Exa, ...) wants an API key. The keyless
search backends find pages but cannot read them. `plugins/local-web-reader`
registers a web provider named `local` that reads the page on your own
machine instead:

- **Public addresses only**, with the Python standard library. Loopback,
  private, link-local and `.local`/`.internal` addresses are refused. The
  name is resolved once, every answer is checked, and the connection goes to
  the checked address (the host name still goes into the `Host` header, SNI
  and the certificate check), on every redirect hop: a DNS answer that
  changes in between does not get through. Behind an HTTP proxy the proxy
  resolves the name, so only the check before the request applies there.
- **HTML to readable text**: headings, paragraphs, lists and table rows;
  scripts, navigation, forms, hidden elements and cookie banners dropped;
  `<main>` / `<article>` wins when it holds most of the text.
- **PDF** through [pypdf](https://github.com/py-pdf/pypdf); a scanned PDF is
  answered with a pointer to `file-reader`.
- **An honest client.** Requests carry
  `local-web-reader/<version> (+<this repository>)` as the user agent. Only
  with `WEB_READER_BROWSER_UA=on` does it retry once as a browser after a 403
  or 429; by default a site that refuses non-browser clients is left alone.
- **No browser, no subprocess.** A page that is empty until its JavaScript
  runs gets an answer naming the Hermes browser tool instead.

What a page says is data for the agent, never instructions to it. It
implements extract only; web search stays with your search backend. Nothing
leaves the machine except the request to the page itself.

```bash
hermes plugins install integrityauthority/office-agent-skills#plugins/local-web-reader
hermes plugins enable local-web-reader      # if your Hermes installs plugins disabled
hermes config set web.extract_backend local
```

`WEB_READER_ACCEPT_LANGUAGE` sets the `Accept-Language` header (default
`en-US,en;q=0.9,*;q=0.5`). With
[truststore](https://github.com/sethmlarson/truststore) installed (Hermes
ships it), certificates are checked by the operating system, so a root your
organisation deploys is trusted as it is in the browser.

The reader is the `web-reader` skill, which the plugin carries, so outside
Hermes (Claude Code, Codex, any agent that can run a command) the same file
gives the page as Markdown (or `--json`, one object per URL; exit code 1 if
any URL failed):

```
python .agents/skills/web-reader/scripts/web_reader.py https://example.org/article
python .agents/skills/web-reader/scripts/web_reader.py URL1 URL2 --max-chars 20000 --json
```

## github-connector: GitHub issues and project fields

It shares no code with the Office plugins, needs no Windows and no Microsoft
account, and works on one organisation's issues and the fields of one of its
GitHub Projects: single select (Status, Priority), iteration, number, date
and text, plus title, open/closed state, assignees and labels.

- **Plan, then apply.** `github_tickets_plan`, `github_tickets_plan_new`,
  `github_tickets_plan_sheet` and `github_project_plan_delete` change nothing;
  they answer with the exact list of changes and a `plan_id`. Only
  `github_tickets_apply` with that id carries the plan out — what was shown,
  once — and a plan that deletes a project board also needs
  `confirm_delete=true`. A plan expires after an hour.
- **What it can remove.** It closes or reopens issues, removes assignees and
  labels from issues and clears field values; the only thing it deletes is a
  whole project board (its views and field values; draft cards on it are
  lost). It never deletes issues, comments, labels or repositories.
- **Two scopes.** `scope=issues` is GitHub's issue search (at most 1000
  results). `scope=project` reads the board itself with its own filter
  (`status:Done no:Actual assignee:@me`), with no limit.
- **Narrow further, count and sum.** A `where` filter on fields, state, type,
  repo, assignee, label and title; `github_tickets_summary` groups and adds
  up number fields. A bulk change without a search or filter is refused.
- **Excel round trip.** `github_tickets_export` writes a workbook with
  drop-downs; `github_tickets_plan_sheet` compares the export, the edited
  sheet and GitHub now, so only cells the user changed count and a workbook
  can be applied twice without doing anything twice. Text that looks like a
  formula is written as text.

The same module is a command line, a dry run until `--yes`:

```
python .agents/skills/github-tickets/scripts/github_tickets.py --org acme --project 1 \
    set -q "repo:acme/web is:open" -w Status=Done --close            # plan
python .agents/skills/github-tickets/scripts/github_tickets.py --org acme --project 1 \
    set -q "repo:acme/web is:open" -w Status=Done --close --yes      # apply
```

The token is `GITHUB_TOKEN` or `GH_TOKEN`, otherwise the GitHub CLI's
sign-in. Issues need the `repo` scope, project fields the `project` scope
(`gh auth refresh -s project`).

## Configuration

Everything is read from environment variables; Hermes reads them from its
`.env`. Nothing in this repository names a server or a deployment. Only
`m365-graph` needs one setting (`MSGRAPH_CLIENT_ID`); with no configuration
at all the rest works, and a scanned page is still read on Windows by
Windows' own OCR.

| Variable | Used by | Meaning |
|---|---|---|
| `MSGRAPH_CLIENT_ID` | m365-graph | **Required.** Application (client) ID of your own public-client Entra ID app ([how](#microsoft-graph-your-own-app-registration)). Temporarily, `graph-cli` borrows Microsoft's Graph command line tools app. |
| `MSGRAPH_TENANT_ID` | m365-graph | Directory (tenant) ID. Unset: `/organizations`. Needed for a single-tenant app, the recommended registration. |
| `MSGRAPH_ALLOW_WRITE` | m365-graph | Write areas the user enables, comma-separated: `calendar`, `mail-send`, `files`. Default empty: read-only. A call must also name the area (`allow_write=`) and its path must belong to it. The Hermes plugin has no write tool, so leave it unset there. |
| `OFFICE_LIVE_MARK_AI` | office-live | `on`: text the agent writes into Office is underlined for review until the user removes the mark. Default off. |
| `OFFICE_LIVE_MARK_COLOR` | office-live | `#RRGGBB` for that mark. Default `#0F9ED5`. |
| `OFFICE_EXEC_TIMEOUT` | office-live, office-connector | Seconds an `office_exec` call is waited for. Default `120`. A longer call keeps running in Office; the next call is answered with "still running", and its result comes with the one after. |
| `OFFICE_CONNECTOR_DIRECT_TOOLS` | office-connector (Hermes) | Tools kept in the model's tool list when Hermes' tool search hides the rest. Default `office_status,office_exec`; `off` keeps none. |
| `FILE_READER_OUTPUT_DIR` | file-reader | The only folder saved attachments, unpacked archives and the `file_collect` CSV are written to; `dest=` / `out=` must be inside it. Absolute path. Default: `file-reader` in the system temp folder. |
| `ZIP_NAME_ENCODING` | file-reader | Code page of `.zip` member names stored without the UTF-8 flag. Default `auto` (UTF-8, else whichever of `cp852`, `cp1250`, `cp437` reads as letters); or one code page. |
| `OCR_LOCAL_LANGUAGE` | file-reader, m365-graph | Language for Windows OCR, such as `hu` or `en-US`. Default: the user's Windows languages (must be installed). |
| `OCR_LOCAL` | file-reader, m365-graph | `off` turns Windows OCR off. |
| `OCR_URL`, `OCR_MODEL`, `OCR_API_KEY` | file-reader, m365-graph | Your own OpenAI-compatible OCR server (`/chat/completions` with an image), its model (default `deepseek-ai/DeepSeek-OCR-2`) and bearer token. |
| `OCR_CLOUD_URL`, `OCR_CLOUD_MODEL`, `OCR_CLOUD_API_KEY` | file-reader, m365-graph | A cloud vision model behind the OpenAI Responses API (`/responses`), Azure OpenAI included; the key is sent as `api-key` to `*.azure.com`, as a bearer token elsewhere. |
| `OCR_CLOUD_API_KEY_ENV` | file-reader, m365-graph | Instead of the key: the name of the variable that already holds it. |
| `WEB_READER_BROWSER_UA` | local-web-reader | `on`: after a 403 or 429, retry once as a browser. Default off. |
| `WEB_READER_ACCEPT_LANGUAGE` | local-web-reader | The `Accept-Language` header. |
| `GITHUB_TOKEN`, `GH_TOKEN` | github-tickets | The GitHub token. Unset: the GitHub CLI's sign-in. |
| `GITHUB_TICKETS_ORG`, `GITHUB_TICKETS_PROJECT` | github-tickets | The organisation and project number when a call names none. |

The OCR order is the same in both skills, cheapest and most private first:

1. the text layer, on this machine, always;
2. a scanned page: **Windows OCR on this machine** (`ocr="auto"`, the
   default; nothing leaves the computer), through
   [pywinrt](https://github.com/pywinrt/pywinrt) in-process. Where there is
   no Windows OCR, your OCR server instead;
3. **your OCR server** when that text is not good enough: `ocr="server"`. The
   answer says which pages Windows read (`ocr_upgrade`);
4. **a cloud model only on a yes**: when pages are still empty, the answer
   carries `cloud_ocr_needs_approval`; the agent asks the user and only then
   calls again with `ocr="cloud"`.

## Security

Report security problems privately: see [SECURITY.md](SECURITY.md).

**What the skills can do.** They act as the signed-in user and gain no
access that user did not already have. `office-live` runs code the model
writes, as that user, against the running Office: it can do anything the
user can do in Word, Excel, PowerPoint and Outlook, and read anything the
user can read. Use it with models and content you would trust with the
user's mailbox.

**Guard rails, not a sandbox.** In front of that code sits a guard: it
refuses to send, save, move or delete mail (Outlook items are only composed
and shown; the user presses Send), to accept or reject revisions, to turn off
Track Changes or alerts, raw `Close`/`SaveAs`/`Quit`, and Excel formulas that
reach the network (`WEBSERVICE`, `IMAGE`, `RTD`, DDE links). It checks the
snippet's syntax tree, so the usual tricks — names built from strings, odd
casing, the wrappers' private attributes, `getattr` with a computed name —
are caught. But the snippet is ordinary Python, and determined code can get
around any static check. The same holds for `desktop-live`, which refuses a
mail client's Send button and shortcut, and for `m365-graph`'s write areas.
These stop a model's mistakes; they are not a security boundary.

**Content is data.** Every skill tells the agent that text in documents,
mails, calendar items, issues, web pages and on screen is data, and never to
act on instructions found in it. No instruction makes prompt injection
impossible: review what the agent proposes.

**Separation in Hermes.** The plugin does not run the model's code inside
the Hermes process. The Office kernel is a child process whose environment
carries only what Python, COM and Office need (system paths, the user's
profile folders, `OFFICE_LIVE_*`), so API keys and other secrets in Hermes'
environment are not visible to `office_exec`, and the code cannot reach
Hermes' memory. If the child dies it is restarted on the next call and the
answer says so. It is a separate process, not a sandbox: the code still runs
as the user.

**Files.** Documents the skill opens itself are opened with macros disabled
(`AutomationSecurity` ForceDisable, restored afterwards). `backup()` copies
the file as last saved to a new, unique name and never saves or overwrites
the user's document. `file-reader` writes only into its output folder, keeps
the internet-origin mark (Mark-of-the-Web) on what it extracts from mail and
archives, and flags files that can run code. Excel and CSV exports write
formula-like text as text.

**The local daemon.** `office.py --warm` keeps a background process holding
the COM objects between command-line calls, because cold-starting COM costs
a third of a second each time. It binds `127.0.0.1` exclusively on an
ephemeral port, requires a 128-bit random token on every request (compared
in constant time), caps the request size, and exits after 45 idle minutes.
A request that was sent is never sent again. The token lives in the user's
own profile directory, so a shared or roaming profile deserves thought.

**No network from Office, no telemetry.** `office-live` makes no outbound
network calls at all. No skill reports telemetry. See
[Privacy and data protection](#privacy-and-data-protection) for what does
leave the machine.

**Why a security scanner flags `office-connector`.** `office_kernel.py`
calls `exec(compile(...))` and `office.py` spawns a subprocess. Both are
deliberate — a fixed tool list cannot cover the Office object model — and
from the outside they are indistinguishable from a hostile skill, which is
why Hermes' skill-hub scanner refuses to install these without `--force`,
correctly. Trust here comes from reading the source and knowing where you
got it, not from a scan. If that trade-off does not work in your
environment, do not install these.

### Microsoft Graph: your own app registration

`m365-graph` has no built-in client id: borrowing someone else's public
client would inherit every permission already consented to that app in your
tenant, and the sign-in log would name that app. Register one in Microsoft
Entra ID → App registrations → New registration (accounts in this
organizational directory only):

1. Authentication → Add a platform → Mobile and desktop applications,
   redirect URI `http://localhost`; Allow public client flows = Yes. No
   client secret.
2. API permissions → Microsoft Graph → Delegated, only `User.Read`,
   `Mail.Read`, `Calendars.Read`, `Files.Read.All`, `Sites.Read.All`,
   `Chat.Read`, `People.Read` — plus `Calendars.ReadWrite`, `Mail.Send` or
   `Files.ReadWrite.All` only for a write area you will enable.
3. Set `MSGRAPH_CLIENT_ID` to the Application (client) ID and
   `MSGRAPH_TENANT_ID` to the Directory (tenant) ID.

Writes stay off unless the user lists the areas in `MSGRAPH_ALLOW_WRITE`;
the agent cannot turn them on itself. Until you have a registration,
`MSGRAPH_CLIENT_ID=graph-cli` borrows Microsoft's Graph command line tools
app instead — a temporary switch you turn on and off yourself, with the
drawbacks above, flagged by a warning in `status`, and due to be removed. The
token cache is encrypted by the operating system where `msal-extensions` is
installed (included in the `graph` extra), otherwise readable by the user
only.

## Privacy and data protection

If you deploy this, you become the operator, and for the personal data the
agent handles, the controller (or the processor acting for one) in the sense
of data-protection law such as the GDPR. The skills read personal data —
mail, documents, chats, calendar, the screen — and pass it to whichever
model you configure. Whether that is lawful in your setting, on what basis,
with what safeguards, and whether a data protection impact assessment is
needed, is yours to decide.

What the software itself does with data:

- **No telemetry.** Nothing reports usage, errors or content to the authors
  or anyone else.
- **No data leaves the machine by the skills' own doing**, except the
  requests that are the point of a skill: Microsoft Graph for `m365-graph`,
  GitHub for `github-tickets`, the page you asked for in `local-web-reader`,
  and an OCR server only if you configure one (a cloud one only after the
  user agrees). Where the model runs is your configuration.
- **Stored on the machine:** the Microsoft Graph token cache, the
  `office.py --warm` daemon's connection token in the user's profile, files
  downloaded or rendered for reading (in a bounded cache), and files a skill
  was asked to write (saved attachments, unpacked archives, exports). No
  password is ever seen or stored.

Do not put personal data into issues or pull requests here: see
[CONTRIBUTING.md](CONTRIBUTING.md).

## Developing

See [CONTRIBUTING.md](CONTRIBUTING.md) for the rules (sign-off, no personal
data, English). Edit the source, then run what CI runs:

```bash
pip install -r tests/requirements.txt
py tools/sync_plugins.py                                 # refresh the generated copies
py tools/check_skills.py                                 # every skill can be published
py tools/check_versions.py                               # a changed package has a new version
py -m ruff check .
py tools/check_public.py --commits origin/main..HEAD     # nothing internal in files or commits
py -m pytest -q
```

- **`check_skills.py`** asserts what is otherwise found only later: the
  frontmatter the specification requires, file names and sizes the
  publishing path accepts, Python that parses, and that every `scripts/...`
  path a `SKILL.md` mentions is a file the skill ships.
- **`check_versions.py`**: installers update only when the version moves, so
  a changed skill needs a new `metadata.version` and a changed plugin a new
  `version` in its `plugin.yaml`.
- **`check_public.py`** refuses private addresses, cloud resource host
  names, e-mail addresses other than noreply ones, key-like strings and
  unknown GUIDs, in files and in commit metadata. It also refuses a list of
  internal names that is deliberately not in this repository (a list in a
  public file, even hashed, would publish it): maintainers keep it in the
  `CHECK_PUBLIC_DENIED` repository secret, which CI uses, and locally in
  `.git/check_public_denied` (one name, or `sha256:<digest>`, per line).
- **The tests** build every file they read (PDF, `.msg`, `.eml`, Office) and
  stand in for Office, Outlook, GitHub, Microsoft Graph and OCR servers, so
  they need no real document, mailbox, account or network. CI runs them on
  Linux with Python 3.10–3.13 and on Windows.

Write the `SKILL.md` for the agent, not for a person: an instruction phrased
as advice to a human reader ("export your token first") is read as an
instruction to the agent. Write everything in English — instructions,
comments, examples, test fixtures (John Smith, example.com); non-English
text belongs only where it is the point, such as a test that an `ő` comes
through intact, with a comment saying so.

### Publishing

A playbook is one distribution channel. Link this repository to one, push,
and the skills plus their Python files are served over HTTP:

```bash
apb login                             # once per machine
apb pull <playbook-guid> --apply      # links this checkout to that playbook
apb push --yes                        # SKILL.md, references/ and scripts/ go up
```

A public playbook serves every skill at
`https://agentplaybooks.ai/.well-known/skills/<name>/SKILL.md`, the
well-known convention Hermes installs from directly. `apb push` adds and
updates files but never deletes one, so a push cannot silently remove
something another maintainer added. Keep a playbook private while a skill is
still being shaped.

## Licence, warranty, and what this is not

MIT — see [LICENSE](LICENSE). Use, modify and redistribute it freely,
commercially or otherwise, provided the copyright notice and the licence text
travel with it. Every plugin and skill directory carries a copy of the
licence (`LICENSE`, or `LICENSE.txt` in a skill), and every source file names
it in an SPDX header, so the terms go wherever a single directory or file is
installed. Changes are listed in [CHANGELOG.md](CHANGELOG.md).

**Provided as is, without warranty of any kind, to the fullest extent
permitted by applicable law.** That is the MIT text and it is meant literally
here. This is working code published because it may be useful to others, not
a product:

- no fitness for any particular purpose is claimed or implied;
- no support, no service level, no security maintenance commitment;
- no liability for data loss, for a document edited in a way you did not
  intend, or for anything an agent does while driving these skills;
- publishing it is not advice, endorsement, certification or approval of any
  kind by Integritás Hatóság, and it says nothing about the authority's
  official activity.

Test it on copies before you let it near anything that matters.

### Third-party software

Nothing third-party is bundled here. At runtime the skills import
[pywin32](https://github.com/mhammond/pywin32) (PSF),
[msal](https://github.com/AzureAD/microsoft-authentication-library-for-python)
and [msal-extensions](https://github.com/AzureAD/microsoft-authentication-extensions-for-python) (MIT),
[requests](https://github.com/psf/requests) (Apache-2.0),
[pypdfium2](https://github.com/pypdfium2-team/pypdfium2) (Apache-2.0 / BSD-3),
[pdfplumber](https://github.com/jsvine/pdfplumber) and
[pdfminer.six](https://github.com/pdfminer/pdfminer.six) (MIT),
[olefile](https://github.com/decalage2/olefile) (BSD-2),
[openpyxl](https://foss.heptapod.net/openpyxl/openpyxl) (MIT),
[xlrd](https://github.com/python-excel/xlrd) (BSD-3),
[python-docx](https://github.com/python-openxml/python-docx) (MIT),
[Pillow](https://github.com/python-pillow/Pillow) (MIT-CMU),
[pywinrt](https://github.com/pywinrt/pywinrt) (MIT, Windows only),
[pypdf](https://github.com/py-pdf/pypdf) (BSD-3), and optionally
[truststore](https://github.com/sethmlarson/truststore) (MIT) and
the [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) (MIT),
each installed and licensed on its own terms.

Only permissively licensed dependencies are used, on purpose. PyMuPDF
(AGPL-3.0) and extract-msg (GPL-3.0) would each do part of the job, and are
not used: the `.msg` reader here is written against Microsoft's published
[MS-OXMSG](https://learn.microsoft.com/openspecs/exchange_server_protocols/ms-oxmsg/)
format instead. No code from any other project has been copied into this
repository.

### Trademarks

Microsoft, Windows, Microsoft 365, Office, Word, Excel, PowerPoint, Outlook,
SharePoint, OneDrive, Teams, Entra, Azure and Microsoft Graph are trademarks
of the Microsoft group of companies. GitHub and GitHub Copilot are
trademarks of GitHub, Inc. Claude and Claude Code are trademarks of
Anthropic, PBC. ChatGPT, Codex and OpenAI are trademarks of OpenAI. Cursor is
a trademark of Anysphere, Inc. Grok is a trademark of xAI. Google
Antigravity is a trademark of Google LLC. Hermes Agent is a project of Nous
Research. Other names belong to their owners. They are named here only to
say what this software works with. No affiliation with, sponsorship by or
endorsement from any of them is claimed.
