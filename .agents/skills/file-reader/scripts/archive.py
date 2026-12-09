# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Zip archives: list them, read one member in place, or unpack them safely.

The safety rules, proven in production document workflows: a member
that would write outside the destination is skipped (an absolute
path, a drive letter, a `..`, a name Windows cannot hold); an encrypted
member is skipped; a member whose compression ratio looks like a zip bomb is
skipped; and the archive, each member and the unpacked total are capped.
Nothing in an archive is ever run.

Where files are written. Unpacking (and saving e-mail attachments in
files.py) writes only inside one output folder: FILE_READER_OUTPUT_DIR when
set, otherwise `file-reader` in the system temp folder. A `dest` is a folder
inside it, given relative to it or as an absolute path that lies in it; a
`..` or any path elsewhere is refused. On Windows the Mark of the Web goes
with the files: when the zip has a Zone.Identifier stream (it came from the
internet or from mail), each extracted file gets one with ZoneId=3 (or the
zip's own zone when it is stricter), so Office opens it in Protected View and
Windows warns before running it. Executable, script and macro-enabled files
are flagged with a `warning` in the answer.

    from archive import list_members, read_member, unpack
    list_members(data)                 # [{index, name, size, ...}]
    read_member(data, "2")             # (name, bytes), by index or by name
    unpack(r"C:\\path\\a.zip")         # into the output folder, or dest= inside it

Member names. A zip made by Windows Explorer or an older archiver stores
names in the machine's DOS code page without the UTF-8 flag, and Python
reads them as cp437, so accented letters come out wrong. Such a name is
decoded again: as UTF-8 when its bytes are valid UTF-8, otherwise with the
code page in ZIP_NAME_ENCODING. The default, `auto`, picks between cp852
(Central European DOS), cp1250 (Central European Windows) and cp437, whichever
reads as letters rather than symbols. Set ZIP_NAME_ENCODING to one code page
(for example cp852) to use only that one.
"""
from __future__ import annotations

import io
import os
import re
import tempfile
import unicodedata
import zipfile
from pathlib import Path

MAX_ZIP_BYTES = 200 * 1024 * 1024
MAX_MEMBERS = 2000
MAX_MEMBER_BYTES = 100 * 1024 * 1024
MAX_TOTAL_BYTES = 500 * 1024 * 1024
BOMB_RATIO = 80                 # uncompressed / compressed, for members over 1 MB
PREVIEW = 40

OUTPUT_ENV = "FILE_READER_OUTPUT_DIR"

# File types that run code when opened, or carry macros. Saving or unpacking
# one is allowed (the user may need it), but the answer says so plainly.
RISKY_SUFFIXES = {
    ".exe", ".dll", ".com", ".scr", ".pif", ".cpl", ".sys", ".drv", ".ocx",
    ".msi", ".msp", ".mst", ".msix", ".msixbundle", ".appx", ".appxbundle", ".appref-ms", ".application",
    ".bat", ".cmd", ".ps1", ".psm1", ".psd1", ".ps1xml", ".vbs", ".vbe", ".js", ".jse", ".wsf", ".wsh",
    ".wsc", ".sct", ".hta", ".jar", ".lnk", ".url", ".scf", ".inf", ".reg", ".chm", ".msc", ".gadget",
    ".settingcontent-ms", ".library-ms", ".iso", ".img", ".vhd", ".vhdx", ".xll", ".iqy", ".slk",
    ".docm", ".dotm", ".xlsm", ".xltm", ".xlam", ".xlsb", ".pptm", ".potm", ".ppam", ".ppsm", ".sldm",
}
RISK_WARNING = ("executable, script or macro-enabled file type: do not open or run it unless the user "
                "trusts where it came from")


class ArchiveError(Exception):
    def __init__(self, message, hint=""):
        super().__init__(message)
        self.hint = hint


# ------------------------------------------------- output folder, safety ---

def output_root() -> Path:
    """The one folder this skill writes extracted and saved files into:
    FILE_READER_OUTPUT_DIR, or `file-reader` in the system temp folder."""
    configured = os.environ.get(OUTPUT_ENV, "").strip().strip('"').strip("'")
    if configured:
        root = Path(os.path.expandvars(os.path.expanduser(configured)))
        if not root.is_absolute():
            raise ArchiveError(f"{OUTPUT_ENV} must be an absolute path, not {configured!r}")
    else:
        root = Path(tempfile.gettempdir()) / "file-reader"
    root.mkdir(parents=True, exist_ok=True)
    return root.resolve()


def output_path(dest, default_name: str) -> Path:
    """Where to write: `dest` (relative to the output folder, or absolute
    inside it), or `default_name` in it. Refuses `..` and any path outside."""
    root = output_root()
    if dest in (None, ""):
        target = root / default_name
    else:
        text = os.path.expandvars(os.path.expanduser(str(dest).strip().strip('"').strip("'")))
        if ".." in re.split(r"[\\/]+", text):
            raise ArchiveError(f"the destination {dest!r} contains '..'",
                               f"Give a folder name inside the output folder {root}.")
        candidate = Path(text)
        # A drive-relative path such as C:name joins to its own drive here and
        # then fails the check below, as it should.
        target = candidate if candidate.is_absolute() else root / candidate
    target = target.resolve()
    if target != root and root not in target.parents:
        raise ArchiveError(f"{target} is outside the output folder {root}",
                           f"Leave dest out, or give a folder inside {root}. To write elsewhere the user "
                           f"sets {OUTPUT_ENV} to a folder they choose.")
    return target


def risk_warning(name) -> str | None:
    """A warning for a file type that runs code or carries macros, else None."""
    return RISK_WARNING if Path(str(name)).suffix.lower() in RISKY_SUFFIXES else None


ZONE_STREAM = ":Zone.Identifier"
INTERNET_ZONE = 3


def zone_of(path) -> int | None:
    """The ZoneId of a file's Mark of the Web, 0 for a stream without one, or
    None when there is no stream (or not Windows, or a file system without
    alternate data streams)."""
    if os.name != "nt":
        return None
    try:
        with open(str(path) + ZONE_STREAM, "r", encoding="utf-8", errors="replace") as handle:
            text = handle.read(4096)
    except OSError:
        return None
    found = re.search(r"^\s*ZoneId\s*=\s*(\d+)", text, re.M)
    return int(found.group(1)) if found else 0


def mark_of_the_web(path, zone: int = INTERNET_ZONE, referrer=None) -> bool:
    """Give a written file the Mark of the Web (an Internet-zone
    Zone.Identifier stream), as a browser or Explorer would. True when it was
    written; False off Windows or where the file system has no streams."""
    if os.name != "nt":
        return False
    lines = ["[ZoneTransfer]", f"ZoneId={max(int(zone), INTERNET_ZONE)}"]
    if referrer:
        lines.append(f"ReferrerUrl={referrer}")
    try:
        with open(str(path) + ZONE_STREAM, "w", encoding="utf-8", newline="\r\n") as handle:
            handle.write("\n".join(lines) + "\n")
        return True
    except OSError:
        return False


UTF8_FLAG = 0x800
AUTO_CODEPAGES = ("cp852", "cp1250", "cp437")


def _name_codepages():
    """The code pages to try for a name stored without the UTF-8 flag."""
    setting = os.environ.get("ZIP_NAME_ENCODING", "").strip().lower()
    if not setting or setting == "auto":
        return AUTO_CODEPAGES
    try:
        "".encode(setting)
    except LookupError:
        return AUTO_CODEPAGES
    return (setting,)


def _score(text):
    """Higher for a name that reads as words. An accented Latin letter counts
    for it; a symbol, box drawing, a control character or a non-Latin letter
    counts against, and so does a capital inside a lower-case word
    (a cp852 name read as cp1250 turns accented letters into such capitals)."""
    score = 0
    previous = ""
    for ch in text:
        if not ch.isascii():
            category = unicodedata.category(ch)
            if category.startswith("L") and unicodedata.name(ch, "").startswith("LATIN"):
                score += 2
                if ch.isupper() and previous.islower():
                    score -= 3
            elif category.startswith("L"):
                score -= 1
            elif category.startswith("C") or 0x2500 <= ord(ch) <= 0x25FF:
                score -= 5
            else:
                score -= 3
        previous = ch
    return score


def member_name(info):
    """The member's file name, decoded right whatever wrote the zip."""
    name = info.filename
    if info.flag_bits & UTF8_FLAG or name.isascii():
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        # Python already decoded it another way (metadata_encoding); keep it.
        return name
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        pass
    best, best_score = name, None
    for codepage in _name_codepages():
        try:
            candidate = raw.decode(codepage)
        except (UnicodeDecodeError, LookupError):
            continue
        score = _score(candidate)
        if best_score is None or score > best_score:
            best, best_score = candidate, score
    return best


def _open(data):
    try:
        return zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ArchiveError(f"not a readable zip ({exc})") from exc


def _refusal(info):
    """Why a member is not read or unpacked, or None."""
    if info.flag_bits & 0x1:
        return "encrypted"
    if info.file_size > MAX_MEMBER_BYTES:
        return "larger than the per-file limit"
    if info.file_size > 1_000_000 and info.compress_size and info.file_size / info.compress_size > BOMB_RATIO:
        return "compression ratio too high"
    return None


def list_members(data):
    """Files in the archive (folders left out), numbered from 1."""
    with _open(data) as archive:
        files = [info for info in archive.infolist() if not info.is_dir()]
        out = []
        for index, info in enumerate(files[:MAX_MEMBERS], 1):
            name = member_name(info)
            row = {"index": index, "name": name, "size": info.file_size,
                   "suffix": Path(name).suffix.lower()}
            refusal = _refusal(info)
            if refusal:
                row["unreadable"] = refusal
            out.append(row)
        return out, len(files)


def read_member(data, selector):
    """(name, bytes) of one member, chosen by its 1-based index or its name
    (case does not matter; a bare file name matches a member in a folder)."""
    with _open(data) as archive:
        files = [info for info in archive.infolist() if not info.is_dir()]
        chosen = None
        text = str(selector).strip()
        if text.isdigit():
            number = int(text)
            if not 1 <= number <= len(files):
                raise ArchiveError(f"there is no member {number}; the archive has {len(files)}")
            chosen = files[number - 1]
        else:
            wanted = text.replace("\\", "/").lower()
            exact = [i for i in files if member_name(i).lower() == wanted]
            tail = [i for i in files if member_name(i).lower().rsplit("/", 1)[-1] == wanted]
            chosen = (exact or tail or [None])[0]
            if chosen is None:
                raise ArchiveError(f"no member named {selector!r}",
                                   "Available: " + ", ".join(f"{n}={member_name(i)}" for n, i in enumerate(files[:30], 1)))
        refusal = _refusal(chosen)
        if refusal:
            raise ArchiveError(f"{member_name(chosen)} is not read: {refusal}")
        with archive.open(chosen) as handle:
            return member_name(chosen).rsplit("/", 1)[-1], handle.read(MAX_MEMBER_BYTES + 1)[:MAX_MEMBER_BYTES]


def _target(root: Path, name: str):
    """Where a member lands inside root, or None when it would escape it."""
    raw = str(name).replace("\\", "/")
    if raw.startswith("/") or re.match(r"^[A-Za-z]:", raw):
        return None
    parts = []
    for part in raw.split("/"):
        if part in ("", "."):
            continue
        if part == ".." or ":" in part or part.endswith((" ", ".")):
            return None
        parts.append(part)
    if not parts:
        return None
    dest = root.joinpath(*parts).resolve()
    base = root.resolve()
    if dest != base and base not in dest.parents:
        return None
    return dest


def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    for n in range(2, 1000):
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise ArchiveError(f"too many files named {path.name}")


def unpack(path, dest=None):
    """Extract a zip into the output folder (a folder named after the zip, or
    dest inside the output folder). Never overwrites: a name that exists gets
    " (2)". A nested zip is extracted as a file, not opened. The zip's Mark
    of the Web is passed on to every file. Returns a summary and the first
    files, not their contents."""
    source = Path(path)
    if source.stat().st_size > MAX_ZIP_BYTES:
        raise ArchiveError(f"the zip is larger than {MAX_ZIP_BYTES} bytes")
    folder = output_path(dest, _safe_folder_name(source.stem, "unpacked"))
    if folder.exists() and not folder.is_dir():
        folder = output_path(None, _safe_folder_name(source.stem, "unpacked") + "-unpacked")
    if folder == source.resolve() or source.resolve() in folder.parents:
        raise ArchiveError("the destination would contain the zip itself")
    folder.mkdir(parents=True, exist_ok=True)
    source_zone = zone_of(source)
    marked = 0

    extracted, skipped, total = [], [], 0
    with zipfile.ZipFile(source) as archive:
        members = [info for info in archive.infolist() if not info.is_dir()]
        if len(members) > MAX_MEMBERS:
            raise ArchiveError(f"the zip has more than {MAX_MEMBERS} files")
        for info in members:
            name = member_name(info)
            target = _target(folder, name)
            if target is None:
                skipped.append({"name": name, "reason": "path escapes the destination"})
                continue
            refusal = _refusal(info)
            if refusal:
                skipped.append({"name": name, "reason": refusal})
                continue
            if total + info.file_size > MAX_TOTAL_BYTES:
                skipped.append({"name": name, "reason": "uncompressed total exceeded"})
                break
            target = _unique(target)
            target.parent.mkdir(parents=True, exist_ok=True)
            written = 0
            with archive.open(info) as src, target.open("wb") as out:
                while written < info.file_size:
                    chunk = src.read(min(1024 * 1024, info.file_size - written))
                    if not chunk:
                        break
                    out.write(chunk)
                    written += len(chunk)
            total += written
            if source_zone is not None and mark_of_the_web(target, source_zone, referrer=str(source)):
                marked += 1
            item = {"path": str(target.relative_to(folder)), "size": written,
                    "suffix": target.suffix.lower()}
            warning = risk_warning(target.name)
            if warning:
                item["warning"] = warning
            extracted.append(item)
    by_suffix = {}
    for item in extracted:
        by_suffix[item["suffix"] or "(none)"] = by_suffix.get(item["suffix"] or "(none)", 0) + 1
    result = {"archive": str(source), "folder": str(folder), "count": len(extracted),
              "by_suffix": by_suffix, "files": extracted[:PREVIEW],
              "files_omitted": max(0, len(extracted) - PREVIEW),
              "mark_of_the_web": bool(marked) and marked == len(extracted)}
    risky = [item["path"] for item in extracted if item.get("warning")]
    if risky:
        result["warnings"] = [f"{len(risky)} file(s) are of an executable, script or macro-enabled type; "
                              "do not open or run them unless the user trusts where they came from: "
                              + ", ".join(risky[:PREVIEW])]
    if skipped:
        result["skipped"] = skipped[:PREVIEW]
    return result


def _safe_folder_name(name, fallback):
    """A file or folder name Windows can hold, from text taken from a file."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (name or "").strip()).strip(". ")
    return (name or fallback)[:120]
