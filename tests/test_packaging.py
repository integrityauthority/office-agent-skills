# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Every plugin directory is one skill packaged for every platform at once:
Hermes (plugin.yaml + __init__.py), Agent Plugins 1.0 (plugin.json), Claude
Code (.claude-plugin/plugin.json), plus the marketplace at the root. These
tests hold the packages to the rules each platform's loader enforces, so a
store rejection is found here first."""
import ast
import json
import re
from pathlib import Path

import pytest

import sync_plugins

ROOT = Path(__file__).resolve().parent.parent
PLUGINS = sync_plugins.PLUGINS

# Agent Plugins 1.0 (the rules Hermes' portable loader applies, too).
AP_SCHEMA = "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json"
AP_FIELDS = {"$schema", "name", "version", "description", "author", "homepage", "repository",
             "license", "keywords", "extensions"}
AP_NAME = re.compile(r"^(?!.*(?:--|\.\.))[a-z0-9](?:[a-z0-9.-]*[a-z0-9])?$")
# Agent Skills.
SKILL_NAME = re.compile(r"^(?!.*--)[a-z0-9]+(?:-[a-z0-9]+)*$")
SKILL_FIELDS = {"name", "description", "license", "compatibility", "metadata", "allowed-tools"}
# Claude Code: names that pass as Anthropic's own are refused.
CLAUDE_RESERVED = re.compile(r"^(claude|anthropic|anthropics|cc-plugin)(-|$)|^claude-code$")


def frontmatter(path: Path) -> dict:
    block = path.read_text(encoding="utf-8").split("---")[1]
    out, current = {}, None
    for line in block.splitlines():
        if not line.strip():
            continue
        if line.startswith(" ") and current:
            key, _, value = line.strip().partition(":")
            out.setdefault(current, {})[key] = value.strip().strip('"')
            continue
        key, _, value = line.partition(":")
        current = key.strip()
        out[current] = value.strip() if value.strip() else {}
    return out


def test_the_sync_is_current():
    drift = sync_plugins.Drift(check=True)
    sync_plugins.sync_shared(drift)
    for plugin, (skill, keywords) in PLUGINS.items():
        sync_plugins.sync_plugin(drift, plugin, skill, keywords)
    assert drift.problems == 0, "run: py tools/sync_plugins.py"


@pytest.mark.parametrize("plugin", PLUGINS)
def test_standard_layout(plugin):
    root = ROOT / "plugins" / plugin
    skill = PLUGINS[plugin][0]
    assert (root / "plugin.yaml").is_file() and (root / "__init__.py").is_file()       # Hermes
    assert (root / "plugin.json").is_file()                                              # Agent Plugins
    assert (root / ".claude-plugin" / "plugin.json").is_file()                           # Claude Code
    assert (root / "skills" / skill / "SKILL.md").is_file()
    assert not (root / "SKILL.md").exists() and not (root / "scripts").exists()          # old layout gone
    assert [p.name for p in (root / "skills").iterdir()] == [skill]


@pytest.mark.parametrize("plugin", PLUGINS)
def test_agent_plugins_manifest(plugin):
    data = json.loads((ROOT / "plugins" / plugin / "plugin.json").read_text(encoding="utf-8"))
    assert data["$schema"] == AP_SCHEMA
    assert set(data) <= AP_FIELDS
    assert AP_NAME.fullmatch(data["name"]) and len(data["name"]) <= 64
    assert set(data["author"]) <= {"name", "email", "url"}
    assert all(isinstance(k, str) for k in data["keywords"])
    assert data["license"] == "MIT"


@pytest.mark.parametrize("plugin", PLUGINS)
def test_all_manifests_agree(plugin):
    yaml_meta = sync_plugins.read_manifest(plugin)
    agent = json.loads((ROOT / "plugins" / plugin / "plugin.json").read_text(encoding="utf-8"))
    claude = json.loads((ROOT / "plugins" / plugin / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    for key in ("name", "version", "description"):
        assert agent[key] == claude[key] == yaml_meta[key], key
    assert agent["name"] == plugin
    assert not CLAUDE_RESERVED.search(claude["name"])


@pytest.mark.parametrize("plugin", PLUGINS)
def test_skill_frontmatter_follows_the_spec(plugin):
    skill = PLUGINS[plugin][0]
    fm = frontmatter(ROOT / "plugins" / plugin / "skills" / skill / "SKILL.md")
    assert set(fm) <= SKILL_FIELDS, set(fm) - SKILL_FIELDS
    assert fm["name"] == skill and SKILL_NAME.fullmatch(skill)
    assert 1 <= len(fm["description"]) <= 1024
    assert len(fm.get("compatibility", "")) <= 500
    assert all(isinstance(v, str) for v in fm.get("metadata", {}).values())


def test_marketplace():
    data = json.loads((ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    assert data["name"] and data["owner"]["name"]
    assert [p["name"] for p in data["plugins"]] == list(PLUGINS)
    for entry in data["plugins"]:
        assert entry["source"].startswith("./") and ".." not in entry["source"]
        source = ROOT / entry["source"]
        assert source.is_dir()
        manifest = json.loads((source / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
        assert manifest["name"] == entry["name"]           # entry name == manifest name




def hermes_tools(plugin: str) -> set[str]:
    manifest = (ROOT / "plugins" / plugin / "plugin.yaml").read_text(encoding="utf-8")
    return set(re.findall(r"^  - (\w+)$", manifest.split("provides_tools:")[1].split("\n\n")[0], re.M))


def kernel_tools(script: Path) -> set[str]:
    """The tools an MCP server script registers: `for fn in (a, b, c): server.tool()(fn)`."""
    build = next(node for node in ast.walk(ast.parse(script.read_text(encoding="utf-8")))
                 if isinstance(node, ast.FunctionDef) and node.name == "_build_server")
    loop = next(node for node in ast.walk(build) if isinstance(node, ast.For))
    return {element.id for element in loop.iter.elts}


def server_scripts(root: Path, servers: dict, variable: str) -> list[Path]:
    """The script each server runs, from its args, as a path inside the plugin."""
    out = []
    for name, server in servers.items():
        assert server["command"] == "python", name
        scripts = [a for a in server["args"] if a.endswith(".py")]
        assert len(scripts) == 1, name
        assert scripts[0].startswith(variable + "/"), "a path outside the plugin breaks on install"
        script = root / scripts[0].removeprefix(variable + "/")
        assert script.is_file(), script
        out.append(script)
    return out


@pytest.mark.parametrize("plugin", sync_plugins.MCP_SERVERS)
def test_claude_mcp_servers_offer_the_hermes_tools(plugin):
    """Claude Code gets a plugin's tools from the MCP servers in its manifest,
    Hermes from plugin.yaml. Both have to offer the same tools, from a script
    the plugin directory ships."""
    root = ROOT / "plugins" / plugin
    claude = json.loads((root / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    scripts = server_scripts(root, claude["mcpServers"], "${CLAUDE_PLUGIN_ROOT}")
    assert set().union(*(kernel_tools(s) for s in scripts)) == hermes_tools(plugin)
    # Every setting a server reads is one the user can set, and nothing else.
    settings = claude.get("userConfig", {})
    for server in claude["mcpServers"].values():
        for key, value in server.get("env", {}).items():
            assert value == "${user_config.%s}" % key and key in settings
    for key, option in settings.items():
        assert re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", key)
        assert {"type", "title", "description"} <= set(option)
        assert set(option) <= {"type", "title", "description", "required", "default", "sensitive"}


@pytest.mark.parametrize("plugin", PLUGINS)
def test_agent_plugins_mcp_json(plugin):
    """Codex, ChatGPT and other Agent Plugins clients start the same servers
    from mcp.json: stdio, ${PLUGIN_ROOT} in args only (never in command)."""
    root = ROOT / "plugins" / plugin
    path = root / "mcp.json"
    if plugin not in sync_plugins.MCP_SERVERS:
        assert not path.exists()
        return
    data = json.loads(path.read_text(encoding="utf-8"))
    assert set(data) == {"$schema", "mcpServers"}
    assert data["$schema"] == "https://agent-plugins.org/schemas/1.0.0/mcp.schema.json"
    for server in data["mcpServers"].values():
        assert server["type"] == "stdio"
        assert set(server) <= {"type", "command", "args", "env", "cwd"}
        assert "${" not in server["command"]
    scripts = server_scripts(root, data["mcpServers"], "${PLUGIN_ROOT}")
    assert set().union(*(kernel_tools(s) for s in scripts)) == hermes_tools(plugin)
    claude = json.loads((root / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    assert set(data["mcpServers"]) == set(claude["mcpServers"])


@pytest.mark.parametrize("plugin", sync_plugins.OPENAI_INTERFACE)
def test_openai_interface(plugin):
    data = json.loads((ROOT / "plugins" / plugin / "plugin.json").read_text(encoding="utf-8"))
    interface = data["extensions"]["com.openai"]["interface"]
    assert interface["displayName"] and interface["shortDescription"] and interface["developerName"]
    assert interface["websiteURL"] == data["homepage"]
    assert all(isinstance(p, str) and p for p in interface.get("defaultPrompt", []))


def test_codex_marketplace():
    """.agents/plugins/marketplace.json: the same plugins as the Claude Code
    marketplace, each a local path from the repository root."""
    data = json.loads((ROOT / ".agents" / "plugins" / "marketplace.json").read_text(encoding="utf-8"))
    assert data["name"] == sync_plugins.MARKETPLACE["name"]
    assert [p["name"] for p in data["plugins"]] == list(PLUGINS)
    for entry in data["plugins"]:
        source = entry["source"]
        assert source["source"] == "local" and source["path"].startswith("./") and ".." not in source["path"]
        assert (ROOT / source["path"] / "plugin.json").is_file()
        assert entry["policy"]["installation"] and entry["policy"]["authentication"] and entry["category"]
