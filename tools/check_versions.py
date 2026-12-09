# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Fail when a skill or plugin changed but its version did not.

Installers decide whether to update by the version number alone: Hermes,
Claude Code and Codex all keep an installed plugin whose version did not
move, so a change shipped without a bump never reaches anyone who already
has the plugin. This compares the working tree with a base revision:

  * a skill under .agents/skills/<skill>/ whose files changed needs a new
    `metadata.version` in its SKILL.md;
  * a plugin under plugins/<plugin>/ whose files changed (its copy of the
    skill included) needs a new `version` in its plugin.yaml.

A file only the sync writes for every package at once (LICENSE, LICENSE.txt)
does not count as a change.

    python tools/check_versions.py                 # against origin/main
    python tools/check_versions.py --base v1.1.2
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
IGNORED = {"LICENSE", "LICENSE.txt"}
SKILL_VERSION = re.compile(r'^\s+version:\s*"?([^"\s]+)"?\s*$', re.M)
PLUGIN_VERSION = re.compile(r"^version:\s*\"?([^\"\s]+)\"?\s*$", re.M)


def git(*args: str) -> str:
    return subprocess.run(["git", *args], cwd=ROOT, check=True, capture_output=True,
                          text=True, encoding="utf-8").stdout


def changed(base: str, path: str) -> list[str]:
    """Files under path that differ between base and the working tree."""
    names = git("diff", "--name-only", base, "--", path).splitlines()
    names += git("ls-files", "--others", "--exclude-standard", "--", path).splitlines()
    return [n for n in names if Path(n).name not in IGNORED and "__pycache__" not in n]


def version_at(base: str, path: str, pattern: re.Pattern[str]) -> str | None:
    try:
        text = git("show", f"{base}:{path}")
    except subprocess.CalledProcessError:
        return None  # new at this revision: nothing to compare with
    match = pattern.search(text)
    return match.group(1) if match else None


def version_now(path: str, pattern: re.Pattern[str]) -> str | None:
    file = ROOT / path
    match = pattern.search(file.read_text(encoding="utf-8")) if file.is_file() else None
    return match.group(1) if match else None


def check(base: str) -> list[str]:
    base = git("merge-base", base, "HEAD").strip() or base
    problems = []
    packages = [(f".agents/skills/{p.name}", f".agents/skills/{p.name}/SKILL.md", SKILL_VERSION)
                for p in sorted((ROOT / ".agents" / "skills").iterdir()) if (p / "SKILL.md").is_file()]
    packages += [(f"plugins/{p.name}", f"plugins/{p.name}/plugin.yaml", PLUGIN_VERSION)
                 for p in sorted((ROOT / "plugins").iterdir()) if (p / "plugin.yaml").is_file()]
    for directory, manifest, pattern in packages:
        files = changed(base, directory)
        if not files:
            continue
        before, now = version_at(base, manifest, pattern), version_now(manifest, pattern)
        if before is not None and before == now:
            problems.append(f"{directory}: {len(files)} file(s) changed (e.g. {files[0]}) "
                            f"but the version in {manifest} is still {now}")
    return problems


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--base", default="origin/main", help="revision to compare with (default origin/main)")
    args = parser.parse_args()
    problems = check(args.base)
    for line in problems:
        print(line)
    if problems:
        print(f"\n{len(problems)} package(s) changed without a version bump.", file=sys.stderr)
        return 1
    print("versions: every changed package has a new version")
    return 0


if __name__ == "__main__":
    sys.exit(main())
