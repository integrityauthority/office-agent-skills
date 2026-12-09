# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""A plugin imports its skill from its own copy. In Hermes another copy of the
same skill (an older install, a skills folder) can sit earlier on sys.path,
and a plugin update keeps sys.modules: the real failure was m365_status
calling a function the older microsoft_graph did not have."""
import ast
import importlib.util
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
PLUGINS = ("ms-graph-connector", "file-connector", "github-connector", "local-web-reader")


def helper_source(plugin: str) -> str:
    tree = ast.parse((ROOT / "plugins" / plugin / "__init__.py").read_text(encoding="utf-8"))
    return "\n".join(ast.unparse(n) for n in tree.body
                     if isinstance(n, ast.FunctionDef) and n.name in ("_import", "_is_current"))


def load(plugin: str):
    path = ROOT / "plugins" / plugin / "__init__.py"
    spec = importlib.util.spec_from_file_location(f"plugin_{plugin.replace('-', '_')}", path,
                                                  submodule_search_locations=[str(path.parent)])
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_every_plugin_has_the_same_import_helper():
    first = helper_source(PLUGINS[0])
    assert "def _import" in first and "def _is_current" in first
    for plugin in PLUGINS[1:]:
        assert helper_source(plugin) == first, plugin


def test_an_older_skill_copy_on_the_path_is_not_used(tmp_path, monkeypatch):
    old = tmp_path / "microsoft_graph.py"
    old.write_text("def status():\n    return 'old'\n", encoding="utf-8")
    monkeypatch.syspath_prepend(str(tmp_path))
    monkeypatch.delitem(sys.modules, "microsoft_graph", raising=False)
    import microsoft_graph as stale
    assert stale.status() == "old"

    mg = load("ms-graph-connector")._load()
    assert hasattr(mg, "enabled_write_areas")
    assert Path(mg.__file__).resolve().is_relative_to((ROOT / "plugins" / "ms-graph-connector").resolve())


def test_a_changed_file_is_imported_again(tmp_path, monkeypatch):
    plugin = load("local-web-reader")
    scripts = tmp_path / "scripts"
    scripts.mkdir()
    (scripts / "web_reader.py").write_text("VERSION = 1\n", encoding="utf-8")
    monkeypatch.setattr(plugin, "_SCRIPTS", scripts)
    monkeypatch.delitem(sys.modules, "web_reader", raising=False)
    assert plugin._reader().VERSION == 1
    assert plugin._reader() is plugin._reader()          # unchanged: the same module
    path = scripts / "web_reader.py"
    path.write_text("VERSION = 2\n", encoding="utf-8")
    stat = path.stat()
    import os
    os.utime(path, ns=(stat.st_atime_ns, stat.st_mtime_ns + 1_000_000_000))
    assert plugin._reader().VERSION == 2


@pytest.mark.parametrize("plugin", PLUGINS)
def test_the_plugin_puts_its_own_scripts_first(plugin):
    module = load(plugin)
    name = {"ms-graph-connector": "microsoft_graph", "file-connector": "files",
            "github-connector": "github_tickets", "local-web-reader": "web_reader"}[plugin]
    loaded = module._import(name)
    assert sys.path[0] == str(module._SCRIPTS)
    assert Path(loaded.__file__).resolve().parent == module._SCRIPTS.resolve()
