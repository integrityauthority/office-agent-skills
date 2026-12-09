# plugins/

The installable packages. **Most of what is here is generated: do not edit
it.** The code lives in [`../.agents/skills/`](../.agents/skills) (and
[`../shared/`](../shared) for code two skills need), and
`python tools/sync_plugins.py` copies it here.

| Plugin | Carries the skill | Hand-written here |
|---|---|---|
| `office-connector` | `office-live` | `plugin.yaml`, `__init__.py` (Hermes tools), `toolcalls.py` |
| `ms-graph-connector` | `m365-graph` | `plugin.yaml`, `__init__.py` |
| `file-connector` | `file-reader` | `plugin.yaml`, `__init__.py` |
| `github-connector` | `github-tickets` | `plugin.yaml`, `__init__.py` |
| `desktop-connector` | `desktop-live` | `plugin.yaml`, `__init__.py` |
| `local-web-reader` | `web-reader` | `plugin.yaml`, `__init__.py` (Hermes' `web_extract` backend) |

Generated in every plugin directory: `skills/<skill>/` (the skill's copy),
`plugin.json` (Agent Plugins 1.0, Codex and ChatGPT), `.claude-plugin/plugin.json`
(Claude Code), `mcp.json` (where the plugin has an MCP server) and `LICENSE`.
Every generated `.py` and `.md` copy starts with a line naming its original.

Why copies: every installer (`hermes plugins install …#plugins/<name>`,
Claude Code, Codex) takes one directory and nothing outside it. CI fails if a
copy drifts from its source (`python tools/sync_plugins.py --check`).
