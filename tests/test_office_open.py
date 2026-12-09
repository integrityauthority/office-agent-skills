# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""open_doc opens a file with its macros disabled and puts the application's
setting back afterwards; backup() never touches the user's file. No Office
needed: fake applications record what was set."""
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402


class FakeDoc:
    def __init__(self, path, app):
        self.FullName, self.Name, self.app = path, os.path.basename(path), app
        self.Saved = True
        self.Path = os.path.dirname(path)

    def Windows(self, n):
        return self


class FakeCollection:
    def __init__(self, app, fail=False):
        self.app, self.fail = app, fail

    def Open(self, **kwargs):
        # What the setting was at the moment the file was opened.
        self.app.seen_at_open = self.app.AutomationSecurity
        if self.fail:
            raise RuntimeError("the file is damaged")
        return FakeDoc(kwargs.get("FileName") or kwargs.get("Filename"), self.app)


class FakeApp:
    Visible = True

    def __init__(self, fail=False):
        self.AutomationSecurity = 1          # msoAutomationSecurityLow, Office's default
        self.seen_at_open = None
        coll = FakeCollection(self, fail)
        self.Documents = self.Workbooks = self.Presentations = coll


@pytest.fixture
def a_file(tmp_path):
    path = tmp_path / "report.docx"
    path.write_bytes(b"original")
    return path


@pytest.mark.parametrize("host", ["word", "excel", "ppt"])
def test_open_doc_disables_macros_and_restores_the_setting(host, a_file, monkeypatch):
    app = FakeApp()
    monkeypatch.setattr(office, "get_app", lambda h, launch=False: app)
    monkeypatch.setattr(office.ai_mark, "see", lambda *a: None)
    office.open_doc(host, str(a_file))
    assert app.seen_at_open == 3            # msoAutomationSecurityForceDisable
    assert app.AutomationSecurity == 1      # put back


def test_the_setting_is_restored_when_the_open_fails(a_file, monkeypatch):
    app = FakeApp(fail=True)
    monkeypatch.setattr(office, "get_app", lambda h, launch=False: app)
    with pytest.raises(RuntimeError):
        office.open_doc("word", str(a_file))
    assert app.seen_at_open == 3
    assert app.AutomationSecurity == 1


def test_an_app_without_the_property_still_opens(a_file, monkeypatch):
    class Recorder:
        def Open(self, **kwargs):
            return FakeDoc(kwargs["FileName"], None)

    class Bare:                      # no AutomationSecurity at all
        Visible = True
        Documents = Recorder()

    monkeypatch.setattr(office, "get_app", lambda h, launch=False: Bare())
    monkeypatch.setattr(office.ai_mark, "see", lambda *a: None)
    pair = office.open_doc("word", str(a_file))
    assert pair[1].FullName == str(a_file)


# ---------------------------------------------------------------- backup ---

class UnsavedDoc:
    """The user's document with edits not saved yet."""

    def __init__(self, path):
        self.FullName, self.Name = str(path), path.name
        self.Saved = False
        self.saves = 0

    def Save(self):
        self.saves += 1


def test_backup_never_saves_or_overwrites_the_users_file(a_file):
    doc = UnsavedDoc(a_file)
    result = office.backup(doc)
    assert doc.saves == 0                               # their file is untouched
    assert a_file.read_bytes() == b"original"
    assert Path(result["backup"]).read_bytes() == b"original"
    assert result["backup"] != str(a_file)
    assert "unsaved_changes_not_in_backup" in result


def test_backups_in_the_same_second_get_different_names(a_file):
    doc = UnsavedDoc(a_file)
    doc.Saved = True
    first = office.backup(doc)["backup"]
    a_file.write_bytes(b"second state")
    second = office.backup(doc)["backup"]
    third = office.backup(doc)["backup"]
    assert len({first, second, third}) == 3
    assert Path(first).read_bytes() == b"original"      # the first backup is kept
    assert Path(second).read_bytes() == b"second state"
