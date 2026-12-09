# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""pyproject.toml's extras install what each plugin.yaml declares."""
import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
EXTRAS = {
    "office": "office-connector",
    "files": "file-connector",
    "graph": "ms-graph-connector",
    "github": "github-connector",
    "web": "local-web-reader",
    "desktop": "desktop-connector",
}


def name(requirement: str) -> str:
    return re.split(r"[<>=!;\s\[]", requirement.strip(), maxsplit=1)[0].lower()


def plugin_dependencies(plugin: str) -> set[str]:
    lines = (ROOT / "plugins" / plugin / "plugin.yaml").read_text(encoding="utf-8").splitlines()
    out, inside = set(), False
    for line in lines:
        if line.startswith("python_dependencies:"):
            inside = True
            continue
        if inside:
            if line.startswith("  - "):
                out.add(name(line[4:]))
            elif line.strip() and not line.lstrip().startswith("#"):
                break
    return out


@pytest.mark.skipif(sys.version_info < (3, 11), reason="tomllib is 3.11+")
def test_every_plugin_dependency_is_in_its_extra():
    import tomllib
    data = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    extras = data["project"]["optional-dependencies"]
    assert set(extras) == set(EXTRAS)
    for extra, plugin in EXTRAS.items():
        missing = plugin_dependencies(plugin) - {name(r) for r in extras[extra]}
        assert not missing, f"pyproject extra [{extra}] lacks {sorted(missing)} from {plugin}/plugin.yaml"
