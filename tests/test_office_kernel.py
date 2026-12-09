# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""office_kernel's COM thread keeps answering COM while it waits for work."""
import sys
import threading
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office_kernel  # noqa: E402


class FakePythoncom:
    def __init__(self):
        self.pumps = 0

    def PumpWaitingMessages(self):
        self.pumps += 1


def test_waiting_for_a_call_pumps_messages():
    """Between calls the thread receives Excel's SheetChange events; without a
    pump Excel shows "waiting for another application to complete an OLE
    action" on every edit the user makes."""
    fake = FakePythoncom()
    request = ("print(1)", None)
    threading.Timer(0.3, lambda: office_kernel._requests.put(request)).start()
    assert office_kernel._next_request(fake) == request
    assert fake.pumps >= 3


def test_a_late_call_answers_busy_then_reports_with_the_next(monkeypatch):
    """A call past the timeout keeps running in Office. Before, the next call
    queued behind it and timed out too, two minutes at a time, and the model
    repeated the action. Now the next call is answered at once, and the late
    result rides along with the first answer after it."""
    import time
    monkeypatch.setenv("OFFICE_EXEC_TIMEOUT", "0.3")
    office_kernel._late.clear()
    office_kernel._running = None

    def worker():
        for _ in range(2):
            code, ticket = office_kernel._requests.get(timeout=5)
            ticket.started()
            time.sleep(0.8 if code == "slow" else 0)
            ticket.finish({"ok": True, "result": code, "stdout": ""})

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    first = office_kernel._submit("slow")
    assert first["ok"] is False and "STILL RUNNING" in first["error"]
    busy = office_kernel._submit("fast")
    assert busy["ok"] is False and "NOT run" in busy["error"]
    assert busy["previous_call"] == "slow"
    time.sleep(0.8)
    after = office_kernel._submit("fast")
    assert after["ok"] is True and after["result"] == "fast"
    assert after["previous_call"]["result"] == "slow" and after["previous_call"]["ok"] is True
    thread.join(2)
    assert office_kernel._submit.__name__ and office_kernel._late == []


# The mistakes one local model made in a row in a single chat, each answered
# with an empty hint before: an import under the plugin's name, a tuple taken
# for the document, a helper guessed from new_mail, and Paragraphs(3) on a new
# document.
import office  # noqa: E402


def _error(code):
    office._seed(office_kernel._NS)
    try:
        office_kernel._run_snippet(code)
    except Exception as e:  # noqa: BLE001 - the error is what is tested
        return e, office.exec_hint(e, office_kernel._NS)
    return None, ""


def test_an_import_under_the_plugin_name_gets_the_helpers():
    office._seed(office_kernel._NS)
    result = office_kernel._run_snippet(
        "real = new_doc\n"
        "from office_connector import new_doc, new_mail, attach\n"
        "new_doc is real")
    assert result["ok"] is True and result["result"] is True


def test_an_unknown_import_says_the_helpers_are_already_there():
    _, hint = _error("import office_tools")
    assert "already defined" in hint


def test_a_tuple_taken_for_the_document_says_unpack_it():
    _, hint = _error("doc = (1, 2)\ndoc.Paragraphs")
    assert "app, doc = new_doc" in hint


def test_a_guessed_new_excel_names_new_doc():
    _, hint = _error("app, wb = new_excel('excel')")
    assert "new_doc('excel')" in hint


def test_a_misspelt_helper_gets_the_close_name():
    _, hint = _error("add_recipient(cc='x')")
    assert "add_recipients" in hint


def test_a_collection_index_past_the_end_explains_word_paragraphs():
    hint = office.exec_hint(RuntimeError(
        "(-2147352567, 'Exception occurred.', (0, 'Microsoft Word', "
        "'The requested member of the collection does not exist.', None))"))
    assert "InsertAfter" in hint
