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
