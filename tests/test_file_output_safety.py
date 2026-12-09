# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""file-reader writes only inside its output folder, keeps the Mark of the Web
on what it writes, warns about executable and macro-enabled files, and keeps
CSV cells from turning into formulas. Every file is generated here."""
import csv
import io
import json
import os
import time
import zipfile
from email.message import EmailMessage

import pytest

import archive
import files


@pytest.fixture
def root(tmp_path, monkeypatch):
    folder = tmp_path / "output"
    monkeypatch.setenv("FILE_READER_OUTPUT_DIR", str(folder))
    return folder


def answer(result):
    return json.loads(result)


def make_zip(path, members):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in members.items():
            z.writestr(name, data)
    path.write_bytes(buf.getvalue())
    return path


def make_eml(path, attachments):
    message = EmailMessage()
    message["From"], message["To"], message["Subject"] = "a@example.com", "b@example.com", "Files"
    message.set_content("See the attachments.")
    for name, data in attachments.items():
        message.add_attachment(data, maintype="application", subtype="octet-stream", filename=name)
    path.write_bytes(message.as_bytes())
    return path


def streams_supported(folder):
    """True on Windows NTFS, where a file can carry a Zone.Identifier stream."""
    if os.name != "nt":
        return False
    probe = folder / "probe.txt"
    probe.write_text("x", encoding="utf-8")
    return archive.mark_of_the_web(probe)


# ---------------------------------------------------------- output folder ---

def test_default_output_folder_is_in_temp(monkeypatch):
    monkeypatch.delenv("FILE_READER_OUTPUT_DIR", raising=False)
    root = archive.output_root()
    assert root.name == "file-reader"


def test_unpack_goes_into_the_output_folder_by_default(tmp_path, root):
    z = make_zip(tmp_path / "bundle.zip", {"a.txt": "x"})
    result = archive.unpack(z)
    assert result["folder"] == str((root / "bundle").resolve())
    assert (root / "bundle" / "a.txt").is_file() and not (tmp_path / "bundle").exists()


@pytest.mark.parametrize("dest", ["..", "../elsewhere", "sub/../../elsewhere", "sub\\..\\..\\x"])
def test_dot_dot_is_refused(tmp_path, root, dest):
    z = make_zip(tmp_path / "bundle.zip", {"a.txt": "x"})
    result = answer(files.run(files.unpack_file, str(z), dest=dest))
    assert result["ok"] is False and ".." in result["error"]


def test_an_absolute_path_elsewhere_is_refused(tmp_path, root):
    z = make_zip(tmp_path / "bundle.zip", {"a.txt": "x"})
    result = answer(files.run(files.unpack_file, str(z), dest=str(tmp_path / "elsewhere")))
    assert result["ok"] is False and "outside the output folder" in result["error"]
    assert "FILE_READER_OUTPUT_DIR" in result["hint"]
    assert not (tmp_path / "elsewhere").exists()


def test_relative_and_absolute_inside_are_accepted(tmp_path, root):
    z = make_zip(tmp_path / "bundle.zip", {"a.txt": "x"})
    first = answer(files.run(files.unpack_file, str(z), dest="case 12"))
    second = answer(files.run(files.unpack_file, str(z), dest=str(root / "case 13")))
    assert first["ok"] and (root / "case 12" / "a.txt").is_file()
    assert second["ok"] and (root / "case 13" / "a.txt").is_file()


def test_attachments_cannot_be_saved_elsewhere(tmp_path, root):
    mail = make_eml(tmp_path / "mail.eml", {"report.pdf": b"%PDF-1.4"})
    refused = answer(files.run(files.save_attachments, str(mail), dest=str(tmp_path / "Startup")))
    assert refused["ok"] is False and not (tmp_path / "Startup").exists()
    saved = answer(files.run(files.save_attachments, str(mail)))
    assert saved["ok"] and saved["folder"].startswith(str(root.resolve()))


def test_collect_csv_only_inside_the_output_folder(tmp_path, root):
    letters = tmp_path / "letters"
    letters.mkdir()
    (letters / "a.txt").write_text("hello", encoding="utf-8")
    refused = answer(files.run(files.collect_files, str(letters), out=str(tmp_path / "table.csv")))
    assert refused["ok"] is False and not (tmp_path / "table.csv").exists()
    done = answer(files.run(files.collect_files, str(letters), out="table.csv"))
    assert done["ok"] and done["csv"] == str((root / "table.csv").resolve())


# ------------------------------------------------------ formula injection ---

@pytest.mark.parametrize("value", ["=HYPERLINK(\"https://evil.example/\")", "+1", "-1+2", "@SUM(A1)",
                                   "\tx", "\rx"])
def test_csv_cells_that_look_like_formulas_stay_text(value):
    assert files.csv_safe(value) == "'" + value
    assert files.csv_safe("plain") == "plain" and files.csv_safe(3) == 3


def test_collect_csv_quotes_a_formula_first_line(tmp_path, root):
    letters = tmp_path / "letters"
    letters.mkdir()
    (letters / "a.txt").write_text('=HYPERLINK("https://evil.example/","click")\nbody', encoding="utf-8")
    done = answer(files.run(files.collect_files, str(letters), out="t.csv"))
    with open(done["csv"], encoding="utf-8-sig", newline="") as handle:
        row = next(csv.DictReader(handle))
    assert row["title"].startswith("'=HYPERLINK")
    assert done["rows"][0]["title"].startswith("=HYPERLINK")     # the answer itself is unchanged


# --------------------------------------------------- risky file types ---

def test_unpack_warns_about_executables_and_macros(tmp_path, root):
    z = make_zip(tmp_path / "bundle.zip", {"invoice.pdf.exe": b"MZ", "budget.xlsm": b"x", "notes.txt": b"x"})
    result = archive.unpack(z)
    flagged = {f["path"] for f in result["files"] if f.get("warning")}
    assert flagged == {"invoice.pdf.exe", "budget.xlsm"}
    assert "2 file(s)" in result["warnings"][0]


def test_saved_attachments_warn_about_scripts(tmp_path, root):
    mail = make_eml(tmp_path / "mail.eml", {"run.js": b"x", "report.pdf": b"%PDF-1.4"})
    result = answer(files.run(files.save_attachments, str(mail)))
    assert [s["name"] for s in result["saved"] if s.get("warning")] == ["run.js"]
    assert "run.js" in result["warnings"][0]


@pytest.mark.parametrize("name", ["a.EXE", "b.ps1", "c.lnk", "d.docm", "e.hta", "f.msi", "g.jar", "h.vbs"])
def test_risky_suffixes(name):
    assert archive.risk_warning(name)


def test_plain_documents_are_not_flagged():
    for name in ("a.pdf", "b.docx", "c.xlsx", "d.txt", "e.png"):
        assert archive.risk_warning(name) is None


# --------------------------------------------------------- Mark of the Web ---

def test_saved_attachments_get_the_mark_of_the_web(tmp_path, root):
    if not streams_supported(tmp_path):
        pytest.skip("needs Windows and NTFS alternate data streams")
    mail = make_eml(tmp_path / "mail.eml", {"report.pdf": b"%PDF-1.4"})
    result = answer(files.run(files.save_attachments, str(mail)))
    assert result["mark_of_the_web"] is True
    assert archive.zone_of(result["saved"][0]["saved_to"]) == 3


def test_unpack_passes_the_zips_mark_on(tmp_path, root):
    if not streams_supported(tmp_path):
        pytest.skip("needs Windows and NTFS alternate data streams")
    marked = make_zip(tmp_path / "marked.zip", {"a.txt": "x", "sub/b.txt": "y"})
    assert archive.mark_of_the_web(marked, zone=4)            # a stricter zone is kept
    result = archive.unpack(marked)
    assert result["mark_of_the_web"] is True
    assert archive.zone_of(root / "marked" / "a.txt") == 4
    assert archive.zone_of(root / "marked" / "sub" / "b.txt") == 4

    plain = make_zip(tmp_path / "plain.zip", {"a.txt": "x"})
    result = archive.unpack(plain)
    assert result["mark_of_the_web"] is False and archive.zone_of(root / "plain" / "a.txt") is None


def test_mark_of_the_web_is_a_no_op_off_windows(tmp_path, monkeypatch):
    monkeypatch.setattr(archive.os, "name", "posix")
    target = tmp_path / "x.txt"
    target.write_text("x", encoding="utf-8")
    assert archive.mark_of_the_web(target) is False and archive.zone_of(target) is None


# ------------------------------------------------------ bounded render cache ---

def test_render_cache_is_pruned(tmp_path):
    folder = tmp_path / "render"
    folder.mkdir()
    now = time.time()
    for n in range(6):
        p = folder / f"p{n}.png"
        p.write_bytes(b"x")
        os.utime(p, (now - n, now - n))
    old = folder / "old.png"
    old.write_bytes(b"x")
    os.utime(old, (now - 30 * 24 * 3600,) * 2)
    files._prune(folder, max_files=4)
    assert sorted(p.name for p in folder.iterdir()) == ["p0.png", "p1.png", "p2.png", "p3.png"]
