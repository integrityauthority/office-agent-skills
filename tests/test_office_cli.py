# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""office.py's command line, the way an agent without the Hermes plugin runs
it: through a pipe, which on Windows defaults to cp1252."""
import io
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402


def test_emit_writes_central_european_text_through_a_cp1252_pipe(monkeypatch):
    raw = io.BytesIO()
    pipe = io.TextIOWrapper(raw, encoding="cp1252")      # what Windows gives a pipe
    monkeypatch.setattr(sys, "stdout", pipe)
    monkeypatch.delenv("HERMES_HOME", raising=False)
    # Encoding test case: ő and ű are not in cp1252, so this only round-trips
    # if office.out switches the pipe to UTF-8.
    name = "Meeting notes – Erdős, Szűcs.docx"
    with pytest.raises(SystemExit) as ended:
        office.out({"document": name})
    pipe.flush()
    assert ended.value.code == 0
    assert json.loads(raw.getvalue().decode("utf-8")) == {"ok": True, "data": {"document": name}}


class _FakeDoc:
    """A Word document the skill created and already saved once."""

    def __init__(self, full_name):
        self.FullName = full_name
        self.Name = Path(full_name).name
        self.saved_in_place = 0
        self.saved_as = []

    def Save(self):
        self.saved_in_place += 1

    def SaveAs(self, path):
        self.saved_as.append(path)
        self.FullName = path


def test_save_as_to_the_path_it_already_has_saves_in_place(tmp_path, monkeypatch):
    # A model edited the report it had made and asked for the same path again.
    target = tmp_path / "riport.docx"
    target.write_bytes(b"")
    doc = _FakeDoc(str(target))
    monkeypatch.setattr(office, "_OWNED", {office._doc_key(doc)})
    monkeypatch.setattr(office, "doc_kind", lambda d: "word")
    assert office.save_as(doc, str(target)) == str(target)
    assert doc.saved_in_place == 1 and doc.saved_as == []


def test_save_as_still_refuses_another_existing_file(tmp_path, monkeypatch):
    other = tmp_path / "masik.docx"
    other.write_bytes(b"")
    doc = _FakeDoc(str(tmp_path / "riport.docx"))
    monkeypatch.setattr(office, "_OWNED", {office._doc_key(doc)})
    monkeypatch.setattr(office, "doc_kind", lambda d: "word")
    with pytest.raises(office.OfficeError) as refused:
        office.save_as(doc, str(other))
    assert "doc.Save()" in refused.value.hint
    assert doc.saved_in_place == 0 and doc.saved_as == []


class _App:
    def __init__(self, count):
        self.Documents = type("Docs", (), {"Count": count})()
        self.quit = 0

    def Quit(self):
        self.quit += 1


class _Closable(_FakeDoc):
    def Close(self, SaveChanges=0):
        self.closed = SaveChanges


@pytest.mark.parametrize("launched, left, quits", [(True, 0, 1), (True, 1, 0), (False, 0, 0)])
def test_close_doc_quits_only_an_empty_app_it_started(monkeypatch, launched, left, quits):
    doc = _Closable("Document1")
    app = _App(left)
    monkeypatch.setattr(office, "_OWNED", {office._doc_key(doc)})
    monkeypatch.setattr(office, "_LAUNCHED", {"word"} if launched else set())
    monkeypatch.setattr(office, "doc_kind", lambda d: "word")
    monkeypatch.setattr(office, "get_app", lambda host, launch=False: app)
    out = office.close_doc(doc)
    assert app.quit == quits and out.get("app_closed", False) is bool(quits)
