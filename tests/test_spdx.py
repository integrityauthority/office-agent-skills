"""Every source file names its licence, so a single file copied out of the
repository still carries the terms (README, "Licence")."""
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def test_every_source_file_has_an_spdx_header():
    files = subprocess.run(["git", "ls-files", "-co", "--exclude-standard", "*.py", "*.ps1"], cwd=ROOT,
                           capture_output=True, text=True, check=True).stdout.splitlines()
    missing = [f for f in files if (ROOT / f).is_file()
               and "SPDX-License-Identifier: MIT" not in (ROOT / f).read_text(encoding="utf-8")[:600]]
    assert not missing, f"add the two SPDX lines any other source file starts with to: {missing}"
