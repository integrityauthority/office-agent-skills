# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""snippet_fix: certain mistakes are corrected before the snippet runs, the
rest get a runnable sample; office.Pair answers as the document."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402
import snippet_fix  # noqa: E402
from snippet_fix import autofix, example_for  # noqa: E402


def namespace():
    ns = {}
    office._seed(ns)
    return ns


def test_unpacking_a_single_item_helper_keeps_the_item():
    code, notes = autofix('app, m = new_mail(subject="x")\nm.Subject', namespace())
    assert code.splitlines()[0] == "m = new_mail(subject='x')"
    assert "returns one object" in notes[0]


def test_an_item_already_held_is_not_unpacked():
    class Item:
        Class = 43
    ns = namespace()
    ns["m"] = Item()
    code, notes = autofix("app2, m2 = m", ns)
    assert code == "m2 = m" and notes


def test_a_real_pair_is_left_alone():
    ns = namespace()
    ns["pair"] = ("app", "doc")
    for code in ("app, doc = new_doc('word')", "app, doc = attach('excel')", "a, b = pair"):
        assert autofix(code, ns) == (code, [])


def same(code: str, expected: str) -> bool:
    """The same Python: before 3.11 ast.unparse writes `(a, b) = ...`."""
    import ast
    return ast.dump(ast.parse(code)) == ast.dump(ast.parse(expected))


def test_guessed_helper_becomes_new_doc():
    code, notes = autofix("app, wb = new_excel(visible=True)", namespace())
    assert same(code, "app, wb = new_doc('excel', visible=True)")
    assert "new_doc('excel'" in notes[0]


def test_close_typo_of_a_helper_is_corrected_but_not_a_name_defined_here():
    code, notes = autofix("insert_contents(m, html='<p>x</p>')", namespace())
    assert code.startswith("insert_content(") and notes
    own = "def insert_contents(*a): pass\ninsert_contents(1)"
    assert autofix(own, namespace()) == (own, [])


def test_zero_index_on_an_office_collection_becomes_one():
    code, notes = autofix("ws = wb.Worksheets(0)\nt = doc.Tables(0)\nx = rows[0]\ny = f(0)", namespace())
    assert "wb.Worksheets(1)" in code and "doc.Tables(1)" in code
    assert "rows[0]" in code and "f(0)" in code
    assert len(notes) == 2


def test_count_called_like_a_method_becomes_the_property():
    code, notes = autofix("n = doc.Paragraphs.Count()\nk = ws.WorksheetFunction.Count(r)", namespace())
    assert "doc.Paragraphs.Count\n" in code + "\n"
    assert "WorksheetFunction.Count(r)" in code
    assert len(notes) == 1


def test_import_of_a_preloaded_helper_from_a_missing_module_is_dropped():
    code, notes = autofix("from office_tools import new_doc, attach\napp, doc = new_doc('word')", namespace())
    assert same(code, "app, doc = new_doc('word')") and notes
    keep = "from json import dumps\nx = 1"
    assert autofix(keep, namespace()) == (keep, [])


def test_nothing_to_fix_returns_the_code_untouched_comments_included():
    code = "# a comment\napp, doc = new_doc('word')  # trailing\ndoc.Content.Text"
    assert autofix(code, namespace()) == (code, [])
    assert autofix("def (", namespace()) == ("def (", [])


def test_samples_for_the_known_errors():
    assert "new_mail(" in example_for("ValueError: too many values to unpack (expected 2)")
    assert "ws.Range(" in example_for("TypeError: The Python instance can not be converted to a COM object")
    assert "Worksheets(1)" in example_for("com_error: (-2147352565, 'Invalid index.', None, None)")
    assert "new_doc(" in example_for("AttributeError: 'tuple' object has no attribute 'Content'")
    assert "insert_content(" in example_for("OfficeError: InsertFile refused", "use insert_content")
    assert example_for("KeyError: 'x'") == ""


def test_pair_unpacks_and_answers_as_the_document():
    class Doc:
        Name = "Jelentés.docx"
    doc = Doc()
    pair = office.Pair("app", doc)
    app, d = pair
    assert (app, d) == ("app", doc) and isinstance(pair, tuple) and len(pair) == 2
    assert pair.Name == "Jelentés.docx"
    pair.Name = "Új.docx"
    assert doc.Name == "Új.docx"
    empty = office.Pair("app", None)
    try:
        empty.Content
    except office.OfficeError as e:
        assert "no document" in str(e)
    else:
        raise AssertionError("expected OfficeError")


def test_kernel_reports_fixes_and_samples():
    import office_kernel
    office_kernel._seed_namespace()
    ok = office_kernel._execute("n = [1, 2, 3]\nfrom office_helpers_x import new_doc\nlen(n)")
    assert ok["ok"] and ok["result"] == 3 and ok["fixed"]
    bad = office_kernel._execute("a, b = 5")
    assert not bad["ok"] and "example" not in bad
    unpack = office_kernel._execute("a, b = [1, 2, 3]")
    assert not unpack["ok"] and "new_mail(" in unpack["example"]
    assert snippet_fix.SINGLE


def test_a_plain_close_becomes_close_doc():
    ns = namespace()
    for code in ("doc.Close()", "doc.Close(0)", "wb.Close(False)", "doc.Close(SaveChanges=0)"):
        fixed, notes = autofix(code, ns)
        assert fixed == f"close_doc({code.split('.')[0]})" and "close_doc" in notes[0], code


def test_a_close_that_saves_or_closes_mail_is_left_to_the_guard():
    ns = namespace()
    for code in ("doc.Close(-1)", "doc.Close(SaveChanges=True)", "app.Documents.Close()",
                 "m = new_mail(subject='x')\nm.Close(1)"):
        assert autofix(code, ns) == (code, []), code
