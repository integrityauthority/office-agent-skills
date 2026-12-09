# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""edit.py (insert_content, remove_content, edit_table) without Office: how
content and places are read, and the guard and hint fixes that came with it.
The COM side is tested live (Word, Excel, PowerPoint, an Outlook draft)."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import edit  # noqa: E402
import office  # noqa: E402
import outlook  # noqa: E402


def test_fold_ignores_case_and_accents():
    assert edit.fold("  ÖSSZEFOGLALTAM a\nszámokat ") == "osszefoglaltam a szamokat"


def test_text_html_and_table_become_segments_in_order():
    parts = edit.segments(text="Első bekezdés.\n\nMásodik.",
                          html="<h2>Cím</h2><table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table><p>Utána</p>",
                          table=[["X"], ["y"]])
    kinds = [k for k, _ in parts]
    assert kinds == ["blocks", "blocks", "table", "blocks", "table"]
    assert [b.get("h") for b in parts[1][1]] == [2]                   # the heading level is kept
    assert parts[2][1] == [["A", "B"], ["1", "2"]]
    assert parts[4][1] == [["X"], ["y"]]


def test_rows_take_lists_dicts_and_html():
    assert edit.rows_of([("a", 1)]) == [["a", 1]]
    assert edit.rows_of([{"név": "x", "db": 2}]) == [["név", "db"], ["x", 2]]
    assert edit.rows_of("<table><tr><td>a<br>b</td></tr></table>") == [["a\nb"]]


def test_nothing_to_insert_says_what_to_give():
    with pytest.raises(office.OfficeError) as err:
        edit.segments()
    assert "table=" in err.value.hint


def test_cells_read_as_hungarian_numbers(monkeypatch):
    monkeypatch.setattr(edit, "_SEPARATORS", (",", "\u00a0"))   # a Hungarian user
    assert edit._cell(6788333139) == "6 788 333 139"
    assert edit._cell(2021) == "2021" and edit._cell(9144).replace(" ", " ") == "9 144"
    assert edit._cell(2.4) == "2,4" and edit._cell(-3.5) == "-3,5"
    assert edit._cell(12345.67).replace(" ", " ") == "12 345,67"
    assert edit._cell(25276).replace(" ", " ") == "25 276"
    assert edit._cell(2.0) == "2" and edit._cell(None) == "" and edit._cell("a\tb") == "a b"
    assert edit._numeric("25 276") and edit._numeric("12,5%") and edit._numeric("100 Ft")
    assert not edit._numeric("682 db — az eljárások 2,7%-a") and not edit._numeric("")


@pytest.mark.parametrize("cells, want", [
    ({(2, 3): "x"}, [(2, 3, "x")]),
    ({"2,3": "x"}, [(2, 3, "x")]),
    ({"C2": "x"}, [(2, 3, "x")]),
    ([(2, 3, "x")], [(2, 3, "x")]),
])
def test_cells_are_named_any_common_way(cells, want):
    assert edit._cell_items(cells) == want


def test_word_positions_map_to_text_with_cell_marks():
    # A table cell's end mark is one position but two characters of Range.Text.
    index = office.text_index("x\r\x07B\r")
    assert index == [0, 1, 3, 4, 5]


class _Rev:
    def __init__(self, start, end):
        self.Type = 2
        self.Range = type("R", (), {"Start": start, "End": end})()


class _Rng:
    def __init__(self, text, revisions):
        self.Text, self.Start, self.Revisions = text, 0, revisions


def test_accepted_text_is_right_after_a_table():
    # "x" in a cell, then "old new" where "old " is a tracked deletion at positions 2-6
    rng = _Rng("x\r\x07old new\r", [_Rev(2, 6)])
    assert office.final_text(rng) == "x\r\x07new\r"


def test_the_pair_and_a_mail_are_accepted_where_a_document_is():
    doc = object()
    assert office.editable(("app", doc)) is doc


class _NotCallable:
    """An early-bound COM class without __call__: an Inspectors collection."""

    def Item(self, i):
        return f"item {i}"


def test_guard_accepts_com_written_the_usual_way():
    g = outlook._Guarded(_NotCallable())
    assert g(1) == "item 1"                    # Inspectors(1) -> Inspectors.Item(1)
    assert g() is g                            # GetInspector() -> the property itself


def test_insertfile_in_a_mail_editor_is_refused_with_the_way_to_do_it(monkeypatch):
    monkeypatch.setattr(outlook.ai_mark, "_typelib", lambda o: "Word")
    editor = outlook._Guarded(type("Doc", (), {"InsertFile": lambda self, p: None})())
    with pytest.raises(office.OfficeError) as err:
        editor.InsertFile
    assert "attachment" in str(err.value) and "insert_content" in err.value.hint


@pytest.mark.parametrize("error, needle", [
    (ValueError("too many values to unpack (expected 2)"), "m = new_mail"),
    (TypeError("The Python instance can not be converted to a COM object"), "ws.Range('A1:B5')"),
    (RuntimeError("(-2147352567, 'Exception occurred.', (0, None, None, None, 0, -2147352565), None)"),
     "count from 1"),
])
def test_the_errors_of_the_last_demo_run_get_a_hint(error, needle):
    assert needle in office.exec_hint(error)


def test_the_editing_helpers_are_in_the_namespace():
    ns = {}
    office._seed(ns)
    assert all(name in ns for name in ("insert_content", "remove_content", "edit_table"))
    assert office.insert_content is edit.insert_content          # from office import ... works too


class _Exploding:
    """A Word range whose Revisions must never be read (it hung Outlook)."""
    Text = "Tisztelt Címzett!\rÖsszefoglaltam."
    Start = 0

    @property
    def Revisions(self):
        raise AssertionError("Revisions read in a mail editor")


def test_final_text_never_reads_a_mail_editors_revisions(monkeypatch):
    monkeypatch.setattr(outlook.ai_mark, "_typelib", lambda o: "Word")
    guarded = outlook._Guarded(_Exploding())
    assert office.in_mail_editor(guarded)
    assert office.final_text(guarded) == _Exploding.Text
    assert office.final_text(_Exploding(), revisions=False) == _Exploding.Text
    assert not office.in_mail_editor(_Exploding())


def test_the_guard_refuses_revisions_and_track_changes_in_a_mail(monkeypatch):
    monkeypatch.setattr(outlook.ai_mark, "_typelib", lambda o: "Word")
    editor = outlook._Guarded(type("Doc", (), {"Revisions": 0, "TrackRevisions": False})())
    with pytest.raises(office.OfficeError) as err:
        editor.Revisions
    assert "hangs Outlook" in str(err.value)
    with pytest.raises(office.OfficeError):
        editor.TrackRevisions = True


def test_the_readback_of_a_mail_insert_reads_no_revisions():
    class Story:
        End = len(_Exploding.Text)

    class Doc:
        Content = Story()

        def Range(self, a, b):
            return _Exploding()
    assert "Összefoglaltam" in edit._around(Doc(), 0, 5, mail=True)


def test_cell_follows_the_users_number_format(monkeypatch):
    monkeypatch.setattr(edit, "_SEPARATORS", (".", ","))       # an English user
    assert edit._cell(12345.67) == "12,345.67" and edit._cell(25276) == "25,276"
    assert edit._cell(2021) == "2021"
