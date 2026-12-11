# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""What the helpers write is checked for Hungarian look-alike letters, a call
answers with its own result only, and the Outlook mistakes of a real session
get a hint that names the way out."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402
import office_kernel  # noqa: E402
import outlook  # noqa: E402

# The opening of the mail a local model wrote (2026-12-11).
MOJIBAKE = ("Elõzetes eligazítást kérek. A saját fejlesztésû MI asszisztensüket "
            "mutatták be, a bort sztenderd ajándéknak minôsítô tárgynak tartottam.")


@pytest.fixture(autouse=True)
def no_notes_left():
    office.text_notes()
    yield
    office.text_notes()


def test_hungarian_look_alikes_become_o_and_u_double_acute():
    fixed = office.fix_text(MOJIBAKE)
    assert "Előzetes" in fixed and "fejlesztésű" in fixed and "minősítő" in fixed
    assert not set("õôû") & set(fixed)
    notes = office.text_notes()
    assert len(notes) == 1 and "4 Hungarian letter(s)" in notes[0]
    assert office.text_notes() == []                    # reported once


def test_circumflex_o_stays_where_the_text_already_has_a_real_o_double_acute():
    text = "A Côte d'Ivoire-i küldöttség elnöke előadást tartott."
    assert office.fix_text(text) == text


@pytest.mark.parametrize("text", [
    "Não há ônibus para a estação.",                    # Portuguese
    "Le gîte est sûr, à côté de l'hôtel.",             # French
    "Price: 10 EUR, Tõnu Õun",                         # too little Hungarian to judge
    "",
    None,
    42,
])
def test_other_languages_and_non_text_are_left_alone(text):
    assert office.fix_text(text) == text
    assert office.text_notes() == []


def test_cjk_in_a_hungarian_text_is_named_not_changed():
    text = "Hogyan járjunk el, ha诸如 beszállítóval állunk üzleti kapcsolatban?"
    assert office.fix_text(text) == text
    notes = office.text_notes()
    assert len(notes) == 1 and "'诸如'" in notes[0] and "replace_all" in notes[0]


def test_mail_html_and_meeting_descriptions_are_fixed():
    assert "Előzetes" in outlook._fragment(html=f"<p>{MOJIBAKE}</p>")
    assert "fejlesztésű" in outlook._fragment(body=MOJIBAKE)
    runs = "".join(t for b in outlook._html_blocks(f"<p>{MOJIBAKE}</p>") for t, _, _ in b["runs"])
    assert "minősítő" in runs


def test_the_kernel_reports_the_fix_in_its_fixed_list(monkeypatch):
    monkeypatch.setattr(office_kernel, "_office_mod", office, raising=False)
    office_kernel._seed_namespace()
    office_kernel._NS["write"] = lambda text: office.fix_text(text)
    answer = office_kernel._execute(f"write({MOJIBAKE!r})")
    assert answer["ok"] and "Előzetes" in answer["result"]
    assert any("Hungarian letter" in note for note in answer["fixed"])


def test_a_call_that_sets_no_result_does_not_return_an_earlier_one():
    """In a kernel that had run for days, a call that only printed came back
    with the close_doc result of an earlier test."""
    office_kernel._seed_namespace()
    office_kernel._run_snippet("result = {'closed': 'document1'}")
    answer = office_kernel._run_snippet("print('only printing')")
    assert answer["result"] is None and answer["stdout"] == "only printing\n"
    ns = {}
    office.run_snippet("result = 1", ns)
    assert office.run_snippet("x = 2", ns)["result"] is None


@pytest.mark.parametrize("error, needles", [
    (AttributeError("'tuple' object has no attribute 'GetNamespace'"), ("current_mail()", "m.Body")),
    (AttributeError("'<win32com.gen_py.Microsoft Outlook 16.0 Object Library._MailItem instance>' "
                    "object has no attribute 'WordEditor'"),
     ("m.GetInspector.WordEditor", "m.Body", "replace_all(m")),
])
def test_the_outlook_mistakes_of_a_real_session_get_a_hint(error, needles):
    hint = office.exec_hint(error)
    assert all(n in hint for n in needles), hint
