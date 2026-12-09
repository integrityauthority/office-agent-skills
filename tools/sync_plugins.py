#!/usr/bin/env python3
# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Build every plugin directory from its skill, for every platform, and fail
if anything drifts.

There is one source of truth for every line here: ``.agents/skills/<skill>/``
(and ``shared/`` for code more than one skill needs). Each directory under
``plugins/`` is the same skill packaged three ways at once:

    plugins/<plugin>/
      plugin.yaml, __init__.py      Hermes Agent (hand-written: the tool adapter)
      plugin.json                   Agent Plugins 1.0 (Codex and ChatGPT, Cursor, Copilot, VS Code, ...)
      mcp.json                      Agent Plugins 1.0: its MCP servers, if it has any (see MCP_SERVERS)
      .claude-plugin/plugin.json    Claude Code, MCP servers included
      skills/<skill>/               the skill itself: SKILL.md, references/ and scripts/, copied
      LICENSE                       the repository's LICENSE (LICENSE.txt in every skill)

``.claude-plugin/marketplace.json`` at the repository root lists them for
Claude Code, and ``.agents/plugins/marketplace.json`` for Codex and ChatGPT. Hermes reads plugin.yaml and ignores plugin.json beside it, so
the three never compete.

The copies are not a design choice, they are what installers need: each one
takes a single directory and nothing outside it. This script makes them
derived artefacts rather than second originals:

    py tools/sync_plugins.py            refresh copies and manifests
    py tools/sync_plugins.py --check    fail if any differ (CI)

Edit the skill, shared/ or plugin.yaml. Run the sync. Commit all of it.
"""
from __future__ import annotations

import argparse
import filecmp
import json
import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

REPOSITORY = "https://github.com/integrityauthority/office-agent-skills"
AUTHOR = {"name": "Integritás Hatóság (Integrity Authority, Hungary)", "url": "https://github.com/integrityauthority"}
LICENSE = "MIT"
AGENT_PLUGINS_SCHEMA = "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json"
AGENT_PLUGINS_MCP_SCHEMA = "https://agent-plugins.org/schemas/1.0.0/mcp.schema.json"
MARKETPLACE = {
    "name": "office-agent-skills",
    "description": "Agent skills for office work: read PDF, e-mail and Office files, work live in "
                   "Word, Excel, PowerPoint and Outlook, search your own Microsoft 365, and "
                   "bulk-manage GitHub issues and project fields.",
}

# plugin directory -> the skill it carries, and discovery keywords.
PLUGINS = {
    "office-connector": ("office-live", ["office", "word", "excel", "powerpoint", "outlook", "windows", "com"]),
    "ms-graph-connector": ("m365-graph", ["microsoft-365", "graph", "onedrive", "sharepoint", "outlook", "teams"]),
    "file-connector": ("file-reader", ["pdf", "ocr", "msg", "eml", "email", "docx", "xlsx", "search"]),
    "github-connector": ("github-tickets", ["github", "issues", "projects", "tickets", "bulk", "excel"]),
    "desktop-connector": ("desktop-live", ["windows", "desktop", "ui-automation", "click", "screen", "window"]),
    "local-web-reader": ("web-reader", ["web", "html", "pdf", "extract", "keyless", "reader"]),
}

# The groups the plugins fall into. Each group stands on its own: no shared
# code, no shared configuration, installed separately. The marketplace carries
# the group as each entry's category, and the README is laid out by group.
CATEGORIES = {
    "office-connector": "office",
    "ms-graph-connector": "office",
    "file-connector": "office",
    "github-connector": "github",
    "desktop-connector": "office",
    "local-web-reader": "web",
}

# The MCP servers a plugin starts, for the hosts that take tools from MCP
# rather than from a Python adapter: Claude Code, and Codex and ChatGPT through
# Agent Plugins' mcp.json. Hermes registers the same tools through plugin.yaml's
# `provides_tools` and __init__.py; a server must offer exactly those (the
# tests check). `script` is relative to the plugin root and runs on the user's
# `python`; `env` lists the settings it reads, which Claude Code fills from
# CLAUDE_EXTRA[plugin]["userConfig"].
MCP_SERVERS = {
    "office-connector": {
        # The warm COM kernel Hermes runs as well: office_status, office_exec, office_reset.
        "office-kernel": {
            "script": "skills/office-live/scripts/office_kernel.py",
            "env": ["OFFICE_LIVE_MARK_AI", "OFFICE_LIVE_MARK_COLOR"],
        },
    },
}

# What only a Claude Code manifest can say. userConfig is the counterpart of a
# Hermes deployment setting: the user is asked when enabling the plugin, and
# the value reaches the server's environment. Empty means what an unset
# variable means.
CLAUDE_EXTRA = {
    "office-connector": {
        "displayName": "Office Connector",
        "userConfig": {
            "OFFICE_LIVE_MARK_AI": {
                "type": "string",
                "title": "Mark the text the agent adds",
                "description": "on: every text the agent writes into Word, Excel, PowerPoint or an Outlook "
                               "draft is underlined for your review until you take the underline off. "
                               "Empty or off: no mark.",
                "default": "",
            },
            "OFFICE_LIVE_MARK_COLOR": {
                "type": "string",
                "title": "Colour of the mark",
                "description": "#RRGGBB for the underline in Word, PowerPoint and Outlook. Empty: #0F9ED5.",
                "default": "",
            },
        },
        # The plugin's own code reaches no host: it talks to Office over COM on
        # this machine. (Outlook itself syncs mail, as it always does.)
        "network": {"hosts": []},
    },
}

# What only Codex and ChatGPT read: extensions["com.openai"] in plugin.json.
OPENAI_INTERFACE = {
    "office-connector": {
        "displayName": "Office Connector",
        "shortDescription": "Work live in Word, Excel, PowerPoint and classic Outlook on Windows.",
        "category": "Productivity",
        "capabilities": ["Read", "Write"],
        "defaultPrompt": [
            "What is open in Office right now?",
            "Fix the spelling in my open Word document as tracked changes.",
            "Draft a reply to the selected e-mail and open it for me to send.",
        ],
    },
}


def claude_mcp_servers(plugin: str) -> dict:
    out = {}
    for name, server in MCP_SERVERS.get(plugin, {}).items():
        entry = {"command": "python", "args": ["${CLAUDE_PLUGIN_ROOT}/" + server["script"]]}
        settings = CLAUDE_EXTRA.get(plugin, {}).get("userConfig", {})
        env = {key: "${user_config.%s}" % key for key in server.get("env", []) if key in settings}
        if env:
            entry["env"] = env
        out[name] = entry
    return out


def agent_plugins_mcp(plugin: str) -> dict:
    """mcp.json: Agent Plugins expands ${PLUGIN_ROOT} in args, never in command."""
    return {"$schema": AGENT_PLUGINS_MCP_SCHEMA, "mcpServers": {
        name: {"type": "stdio", "command": "python", "args": ["${PLUGIN_ROOT}/" + server["script"]]}
        for name, server in MCP_SERVERS.get(plugin, {}).items()}}


# What travels from a skill directory. Anything else stays there.
COPIED = ("SKILL.md", "LICENSE.txt", "references", "scripts")

# The licence has to travel with every copy (MIT: "shall be included in all
# copies or substantial portions"), and a skill or plugin is installed as one
# directory, so each gets the repository's LICENSE. A skill's copy is named
# LICENSE.txt because the skill stores accept only files with a known
# extension (tools/check_skills.py).
LICENSE_FILE = ROOT / "LICENSE"

# Modules more than one skill needs. A skill has to stay self-contained -- it
# is installed as one directory -- so each gets a copy in its scripts/, made
# from the one source under shared/. Step one of every run, so the plugin
# copies then pick the fresh file up like any other script.
SHARED = {
    "shared/pdfread.py": ("file-reader", "m365-graph"),
}


# Every copied .py and .md file says, in its first lines, that it is a copy
# and where the original is, so nobody fixes a bug in the copy by mistake.
GENERATED = "GENERATED by tools/sync_plugins.py from {source}. Do not edit this copy: edit {source} and run the sync."


def marked(source: Path) -> bytes | None:
    """The bytes a copy of source should have, with the GENERATED line; None
    for a file copied as it is (LICENSE and other non-text files). A source
    that is itself a marked copy (shared/ modules inside a skill) keeps the
    line it has, which already names the real original."""
    if source.suffix not in (".py", ".md"):
        return None
    text = source.read_bytes().decode("utf-8")
    if "GENERATED by tools/sync_plugins.py" in text[:800]:
        return text.encode("utf-8")
    note = GENERATED.format(source=source.relative_to(ROOT).as_posix())
    lines = text.split("\n")
    if source.suffix == ".py":
        # After the shebang and the SPDX lines: those stay first.
        at = 0
        while at < len(lines) and lines[at].startswith("#"):
            at += 1
        lines.insert(at, "# " + note)
    elif lines and lines[0] == "---" and "---" in lines[1:]:
        # After the frontmatter: a SKILL.md has to start with it.
        lines.insert(lines.index("---", 1) + 1, f"<!-- {note} -->")
    else:
        lines.insert(0, f"<!-- {note} -->")
    return "\n".join(lines).encode("utf-8")


class Drift:
    def __init__(self, check: bool):
        self.check = check
        self.problems = 0

    def file(self, source: Path, destination: Path, label: str):
        expected = marked(source)
        if expected is None:
            if destination.is_file() and filecmp.cmp(source, destination, shallow=False):
                return
        elif destination.is_file() and destination.read_bytes() == expected:
            return
        if self.check:
            print(f"     {label} differs from {source.relative_to(ROOT).as_posix()}")
            self.problems += 1
            return
        destination.parent.mkdir(parents=True, exist_ok=True)
        if expected is None:
            shutil.copy2(source, destination)
        else:
            destination.write_bytes(expected)
        print(f"     copied {label}")

    def text(self, content: str, destination: Path, label: str):
        if destination.is_file() and destination.read_text(encoding="utf-8") == content:
            return
        if self.check:
            print(f"     {label} is out of date")
            self.problems += 1
            return
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_text(content, encoding="utf-8", newline="\n")
        print(f"     wrote {label}")

    def remove(self, path: Path, label: str):
        if not path.exists():
            return
        if self.check:
            print(f"     {label} should not exist any more")
            self.problems += 1
            return
        shutil.rmtree(path) if path.is_dir() else path.unlink()
        print(f"     removed {label}")


def skill_files(skill: str) -> list[tuple[Path, Path]]:
    """(source, path relative to the skill directory) for one skill."""
    base = ROOT / ".agents" / "skills" / skill
    out = []
    for name in COPIED:
        item = base / name
        if item.is_file():
            out.append((item, Path(name)))
        elif item.is_dir():
            for child in sorted(item.rglob("*")):
                if child.is_file() and "__pycache__" not in child.parts:
                    out.append((child, child.relative_to(base)))
    return out


def read_manifest(plugin: str) -> dict:
    """name, version and description from plugin.yaml, without a YAML library:
    flat `key: value` lines, and a folded `key: >-` block."""
    lines = (ROOT / "plugins" / plugin / "plugin.yaml").read_text(encoding="utf-8").splitlines()
    out, i = {}, 0
    while i < len(lines):
        match = re.match(r"^([a-z_]+):\s*(.*)$", lines[i])
        i += 1
        if not match:
            continue
        key, value = match.groups()
        if value in (">-", ">", "|"):
            block = []
            while i < len(lines) and (lines[i].startswith("  ") or not lines[i].strip()):
                block.append(lines[i].strip())
                i += 1
            value = " ".join(part for part in block if part)
        out[key] = value.strip().strip('"').strip("'")
    return out


def manifests(plugin: str, keywords: list[str]) -> tuple[str, str]:
    meta = read_manifest(plugin)
    common = {
        "name": meta["name"],
        "version": meta["version"],
        "description": meta["description"],
        "author": AUTHOR,
        "homepage": f"{REPOSITORY}/tree/main/plugins/{plugin}",
        "repository": REPOSITORY,
        "license": LICENSE,
        "keywords": keywords,
    }
    agent_plugins = {"$schema": AGENT_PLUGINS_SCHEMA, **common}
    if plugin in OPENAI_INTERFACE:
        agent_plugins["extensions"] = {"com.openai": {"interface": {
            **OPENAI_INTERFACE[plugin], "developerName": AUTHOR["name"], "websiteURL": common["homepage"]}}}
    extra = dict(CLAUDE_EXTRA.get(plugin, {}))
    display = {"displayName": extra.pop("displayName")} if "displayName" in extra else {}
    claude = {"name": common["name"], **display, **common, **extra}
    if plugin in MCP_SERVERS:
        claude["mcpServers"] = claude_mcp_servers(plugin)
    return (json.dumps(agent_plugins, ensure_ascii=False, indent=2) + "\n",
            json.dumps(claude, ensure_ascii=False, indent=2) + "\n")


def marketplace() -> str:
    entries = []
    for plugin in PLUGINS:
        meta = read_manifest(plugin)
        entries.append({"name": meta["name"], "source": f"./plugins/{plugin}", "description": meta["description"],
                        "category": CATEGORIES[plugin]})
    data = {"name": MARKETPLACE["name"], "description": MARKETPLACE["description"],
            "owner": {"name": AUTHOR["name"]}, "plugins": entries}
    return json.dumps(data, ensure_ascii=False, indent=2) + "\n"


def codex_marketplace() -> str:
    """.agents/plugins/marketplace.json, the marketplace Codex and ChatGPT read.
    Source paths are relative to the repository root."""
    entries = []
    for plugin in PLUGINS:
        entries.append({"name": read_manifest(plugin)["name"],
                        "source": {"source": "local", "path": f"./plugins/{plugin}"},
                        "policy": {"installation": "AVAILABLE", "authentication": "ON_INSTALL"},
                        "category": "Productivity"})
    data = {"name": MARKETPLACE["name"], "interface": {"displayName": "Office Agent Skills"},
            "plugins": entries}
    return json.dumps(data, ensure_ascii=False, indent=2) + "\n"


def sync_shared(drift: Drift):
    for source_rel, skills in SHARED.items():
        source = ROOT / source_rel
        for skill in skills:
            drift.file(source, ROOT / ".agents" / "skills" / skill / "scripts" / source.name,
                       f"{skill}/scripts/{source.name}")


def sync_license(drift: Drift):
    for skill in sorted(p for p in (ROOT / ".agents" / "skills").iterdir() if (p / "SKILL.md").is_file()):
        drift.file(LICENSE_FILE, skill / "LICENSE.txt", f"{skill.name}/LICENSE.txt")
    for plugin in sorted(p for p in (ROOT / "plugins").iterdir() if (p / "plugin.yaml").is_file()):
        drift.file(LICENSE_FILE, plugin / "LICENSE", f"{plugin.name}/LICENSE")


def sync_plugin(drift: Drift, plugin: str, skill: str, keywords: list[str]):
    target = ROOT / "plugins" / plugin
    if not (target / "plugin.yaml").is_file():
        print(f"FAIL {plugin}: no plugin.yaml")
        drift.problems += 1
        return
    before = drift.problems
    skill_dir = target / "skills" / skill
    expected = skill_files(skill)
    for source, relative in expected:
        drift.file(source, skill_dir / relative, f"{plugin}/skills/{skill}/{relative.as_posix()}")

    # A file dropped from the skill has to disappear from the plugin too,
    # otherwise the plugin keeps shipping code nobody maintains any more.
    wanted = {skill_dir / relative for _, relative in expected}
    for existing in sorted((target / "skills").rglob("*")) if (target / "skills").is_dir() else []:
        if existing.is_file() and existing not in wanted and "__pycache__" not in existing.parts:
            drift.remove(existing, f"{plugin}/{existing.relative_to(target).as_posix()}")
    for other in sorted((target / "skills").iterdir()) if (target / "skills").is_dir() else []:
        if other.is_dir() and other.name != skill:
            drift.remove(other, f"{plugin}/skills/{other.name}/")
    # The layout before the per-platform packaging kept the skill at the root.
    drift.remove(target / "SKILL.md", f"{plugin}/SKILL.md (moved to skills/{skill}/)")
    drift.remove(target / "scripts", f"{plugin}/scripts/ (moved to skills/{skill}/)")

    agent_plugins, claude = manifests(plugin, keywords)
    drift.text(agent_plugins, target / "plugin.json", f"{plugin}/plugin.json")
    drift.text(claude, target / ".claude-plugin" / "plugin.json", f"{plugin}/.claude-plugin/plugin.json")
    if plugin in MCP_SERVERS:
        drift.text(json.dumps(agent_plugins_mcp(plugin), ensure_ascii=False, indent=2) + "\n",
                   target / "mcp.json", f"{plugin}/mcp.json")
    else:
        drift.remove(target / "mcp.json", f"{plugin}/mcp.json")

    if drift.problems == before:
        print(f"ok   {plugin} <- {skill} ({len(expected)} file(s), 3 manifests)")
    else:
        print(f"FAIL {plugin}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--check", action="store_true",
                        help="report drift and exit non-zero instead of writing")
    arguments = parser.parse_args()

    drift = Drift(arguments.check)
    sync_shared(drift)
    sync_license(drift)
    for plugin, (skill, keywords) in PLUGINS.items():
        sync_plugin(drift, plugin, skill, keywords)
    drift.text(marketplace(), ROOT / ".claude-plugin" / "marketplace.json", ".claude-plugin/marketplace.json")
    drift.text(codex_marketplace(), ROOT / ".agents" / "plugins" / "marketplace.json",
               ".agents/plugins/marketplace.json")

    print()
    if drift.problems:
        print(f"{drift.problems} file(s) out of step. Run: py tools/sync_plugins.py", file=sys.stderr)
        return 1
    print("Plugins match their skills.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
