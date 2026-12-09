# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Fail if anything in this repository looks like it belongs inside one
organisation rather than in a public repository.

This repo is public. The skills here are used inside a public body whose
internal hostnames, model deployments and staff addresses must not end up in
it, and a commit cannot be taken back once someone has fetched it. The values
that make a skill work in a particular place (endpoints, model names, keys)
come from the environment at install time, never from a default in the code.

What it looks for, in every tracked file:

- internal names: server code names and internal domains, from a list kept
  outside the repository (see DENIED_ENV below)
- private IPv4 addresses
- Azure resource hostnames (``<name>.openai.azure.com`` and friends)
- e-mail addresses other than GitHub's noreply form
- strings shaped like keys: long hex runs, known token prefixes
- GUIDs, except the public Microsoft identifiers listed in ``ALLOWED_GUIDS``

With ``--commits A..B`` it also checks every commit in that range: the author
and committer e-mail, and the message. That is how CI checks a pull request.

    python tools/check_public.py
    python tools/check_public.py --commits origin/main..HEAD
    python tools/check_public.py --digest some-name     # a sha256: line for the list

Exit status 1 and one line per finding when something matches. A finding that
is genuinely public goes into an allowlist below, with a comment saying why.
"""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

# Names that must not appear: internal server code names and internal domains.
# They are NOT in this repository. A list of them in a public file, even as
# plain SHA-256 digests, publishes them: short names fall to a dictionary in
# seconds. They come from outside the checkout instead, one per line, a name
# or `sha256:<hex digest of the lower-cased name>`:
#
#   * the CHECK_PUBLIC_DENIED environment variable (in CI: a repository
#     secret of the same name), or
#   * the file .git/check_public_denied in a maintainer's clone, which git
#     never tracks.
#
# Without either the internal-name check is skipped with a note; with
# CHECK_PUBLIC_REQUIRE_DENIED=1 (CI on the main branch) that is an error.
DENIED_ENV = "CHECK_PUBLIC_DENIED"
DENIED_FILE = ROOT / ".git" / "check_public_denied"
DENIED_DIGESTS: set[str] = set()


def load_denied() -> bool:
    """Fill DENIED_DIGESTS from the environment or the local file. True if any."""
    text = os.environ.get(DENIED_ENV, "")
    if not text.strip() and DENIED_FILE.is_file():
        text = DENIED_FILE.read_text(encoding="utf-8")
    for raw in re.split(r"[\n,]", text):
        entry = raw.strip()
        if not entry or entry.startswith("#"):
            continue
        if entry.lower().startswith("sha256:"):
            DENIED_DIGESTS.add(entry[7:].strip().lower())
        else:
            DENIED_DIGESTS.add(_digest(entry))
    return bool(DENIED_DIGESTS)


ALLOWED_GUIDS = {
    # Microsoft Graph Command Line Tools: Microsoft's own public client id,
    # behind m365-graph's temporary, opt-in MSGRAPH_CLIENT_ID=graph-cli switch.
    "14d82eec-204b-4c2f-b7e8-296a70dab67e",
    # Outlook.Application's CLSID, published by Microsoft; office-live's guard
    # refuses it like the ProgID.
    "0006f03a-0000-0000-c000-000000000046",
    # Windows UI Automation: CLSID_CUIAutomation and IID_IUIAutomation, from the
    # Windows SDK header UIAutomationClient.h (desktop-live's uia.py).
    "ff48dba4-60ef-4201-aa87-54103eef594e",
    "30cbe57d-d9d0-452a-ab13-7ac5ac4825ee",
}

# Placeholders the docs use on purpose.
ALLOWED_AZURE_HOSTS = {"example-resource", "your-resource", "contoso"}

# noreply forms, and the placeholder domains the docs use in examples
# (pelda.hu is Hungarian for example.com; a@b.hu style one-letter domains).
ALLOWED_EMAIL = re.compile(
    r"(@users\.noreply\.github\.com$|@example\.(com|org|net)$|@pelda\.hu$"
    r"|@[a-z]\.[a-z]{2,3}$|^noreply@anthropic\.com$|^noreply@github\.com$)",
    re.I,
)

CHECKS: list[tuple[str, re.Pattern[str]]] = [
    ("private IP", re.compile(
        r"\b(?:10(?:\.\d{1,3}){3}|192\.168(?:\.\d{1,3}){2}|172\.(?:1[6-9]|2\d|3[01])(?:\.\d{1,3}){2})\b")),
    ("Azure resource", re.compile(
        r"\b([a-z0-9][a-z0-9-]{1,62})\.(?:openai|cognitiveservices|services\.ai|search\.windows)"
        r"\.(?:azure\.com|net)\b", re.I)),
    ("e-mail address", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")),
    ("key-like hex", re.compile(r"\b[0-9a-fA-F]{32,}\b")),
    ("token prefix", re.compile(
        r"\b(?:apb_live_|sk-(?:proj-|ant-)?|ghp_|gho_|github_pat_|xox[abp]-|AKIA)[A-Za-z0-9_-]{8,}")),
    ("GUID", re.compile(r"\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b", re.I)),
]

# Files that describe the patterns above and so would match themselves.
SELF = {
    "tools/check_public.py",
    # Its tests feed it a sample of each finding on purpose.
    "tests/test_check_public.py",
}


# A GitHub Action pinned to a commit (`uses: owner/repo@<40 hex>`): the
# commit id of a public repository, not a key.
ACTION_PIN = re.compile(r"\buses:\s*[\w.-]+/[\w./-]+@([0-9a-f]{40})\b")


def allowed(kind: str, match: re.Match[str]) -> bool:
    text = match.group(0)
    if kind == "key-like hex":
        pin = ACTION_PIN.search(match.string)
        return bool(pin and pin.group(1) == text)
    if kind == "GUID":
        return text.lower() in ALLOWED_GUIDS
    if kind == "Azure resource":
        return match.group(1).lower() in ALLOWED_AZURE_HOSTS
    if kind == "e-mail address":
        return bool(ALLOWED_EMAIL.search(text))
    return False


def tracked_files() -> list[str]:
    out = subprocess.run(["git", "ls-files", "-z"], cwd=ROOT, check=True,
                         capture_output=True).stdout
    return [p for p in out.decode("utf-8").split("\0") if p]


_TOKEN = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*[A-Za-z0-9]|[A-Za-z0-9]")


def _digest(word: str) -> str:
    return hashlib.sha256(word.lower().encode("utf-8")).hexdigest()


def denied_names(line: str) -> list[str]:
    """Tokens of the line whose name, part or domain suffix is denied."""
    hits = []
    for token in _TOKEN.findall(line):
        candidates = {token}
        parts = [p for p in re.split(r"[._-]", token) if p]
        # Every run of consecutive parts, so a hyphenated denied name is found
        # inside a longer token too (name-swap, NAME_LOCAL_URL).
        for i in range(len(parts)):
            for j in range(i + 1, len(parts) + 1):
                for joiner in ("-", "_", "."):
                    candidates.add(joiner.join(parts[i:j]))
        labels = token.split(".")
        candidates.update(".".join(labels[i:]) for i in range(len(labels) - 1))
        if any(_digest(c) in DENIED_DIGESTS for c in candidates):
            hits.append(token)
    return hits


def scan_text(label: str, text: str) -> list[str]:
    found = []
    for lineno, line in enumerate(text.splitlines(), 1):
        for token in denied_names(line):
            found.append(f"{label}:{lineno}: internal name: {token}")
        for kind, pattern in CHECKS:
            for m in pattern.finditer(line):
                if not allowed(kind, m):
                    found.append(f"{label}:{lineno}: {kind}: {m.group(0)}")
    return found


def scan_files() -> list[str]:
    found = []
    for rel in tracked_files():
        if rel in SELF or not (ROOT / rel).is_file():
            continue  # this file, or one deleted but not yet staged
        data = (ROOT / rel).read_bytes()
        if b"\0" in data[:8192]:
            continue  # binary
        found += scan_text(rel, data.decode("utf-8", errors="replace"))
    return found


# Dependabot's messages quote the commit ids and the release notes of the
# public action it bumps (ids, maintainers' addresses): for its commits only
# the internal names are checked.
DEPENDABOT = "49699333+dependabot[bot]@users.noreply.github.com"


def scan_commits(rng: str) -> list[str]:
    out = subprocess.run(
        ["git", "log", "--format=%h%x00%an <%ae>%x00%cn <%ce>", rng],
        cwd=ROOT, check=True, capture_output=True, text=True, encoding="utf-8").stdout
    found = []
    for line in out.splitlines():
        sha, author, committer = line.split("\0")
        for role, who in (("author", author), ("committer", committer)):
            email = who[who.rfind("<") + 1:-1]
            if email and not ALLOWED_EMAIL.search(email):
                found.append(f"commit {sha}: {role} e-mail is not a noreply address: {email}")
        # A commit message is as public as the code.
        message = subprocess.run(["git", "log", "-1", "--format=%B", sha], cwd=ROOT, check=True,
                                 capture_output=True, text=True, encoding="utf-8").stdout
        if author.endswith(f"<{DEPENDABOT}>"):
            found += [f"commit {sha} message:{n}: internal name: {t}"
                      for n, line in enumerate(message.splitlines(), 1) for t in denied_names(line)]
        else:
            found += scan_text(f"commit {sha} message", message)
    return found


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--commits", metavar="RANGE",
                    help="also check commit e-mails and messages in this range, e.g. origin/main..HEAD")
    ap.add_argument("--digest", metavar="NAME", help="print the sha256: line for NAME and exit")
    args = ap.parse_args()
    if args.digest:
        print(f"sha256:{_digest(args.digest)}")
        return 0

    if not load_denied():
        if os.environ.get("CHECK_PUBLIC_REQUIRE_DENIED") == "1":
            print(f"{DENIED_ENV} is empty: the internal-name list is required here.", file=sys.stderr)
            return 2
        print(f"note: internal-name check skipped ({DENIED_ENV} not set, no "
              f".git/check_public_denied)", file=sys.stderr)

    found = scan_files()
    if args.commits:
        found += scan_commits(args.commits)

    for line in found:
        print(line)
    if found:
        print(f"\n{len(found)} finding(s). This repository is public: move the value "
              "into an environment variable set by the installer, or add a genuinely "
              "public value to the allowlist in tools/check_public.py.", file=sys.stderr)
        return 1
    print("public-safety check: clean")
    return 0


if __name__ == "__main__":
    sys.exit(main())
