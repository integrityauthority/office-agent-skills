# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""The Hermes plugin runs the kernel as a child process with a scrubbed
environment. The parent's side (KernelChild) is tested against small fake
children; the real child is run once without Office, on code that never
touches COM."""
import json
import os
import sys
import textwrap
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import office_kernel  # noqa: E402

SECRETS = {"OPENAI_API_KEY": "sk-1", "ANTHROPIC_API_KEY": "sk-2", "HERMES_HOME": "C:\\h",
           "GITHUB_TOKEN": "ghp", "PYTHONPATH": "C:\\evil", "AWS_SECRET_ACCESS_KEY": "x"}


def test_child_environment_keeps_only_what_office_needs():
    env = dict(SECRETS, SystemRoot="C:\\Windows", Path="C:\\Windows", TEMP="C:\\t",
               OFFICE_LIVE_MARK_AI="on", OFFICE_EXEC_TIMEOUT="30",
               **{"ProgramFiles(x86)": "C:\\PF86", "PROCESSOR_ARCHITECTURE": "AMD64",
                  "CommonProgramFiles": "C:\\CPF", "USERPROFILE": "C:\\u"})
    kept = office_kernel.child_environment(env)
    assert not set(SECRETS) & set(kept)
    assert kept["SystemRoot"] == "C:\\Windows" and kept["Path"] == "C:\\Windows"
    for name in ("OFFICE_LIVE_MARK_AI", "OFFICE_EXEC_TIMEOUT", "ProgramFiles(x86)",
                 "PROCESSOR_ARCHITECTURE", "CommonProgramFiles", "USERPROFILE", "TEMP"):
        assert name in kept


def test_serve_jsonl_answers_every_line(monkeypatch):
    monkeypatch.setattr(office_kernel, "office_exec",
                        lambda code: json.dumps({"ok": True, "result": code, "fixed": ["x"]}))
    monkeypatch.setattr(office_kernel, "office_status", lambda: json.dumps({"ok": True, "result": "st"}))

    def broken_reset():
        raise RuntimeError("boom")

    monkeypatch.setattr(office_kernel, "office_reset", broken_reset)
    sent = []
    lines = [json.dumps({"id": 1, "op": "exec", "code": "á = 1"}).encode() + b"\n",
             b"\n",
             b"not json\n",
             json.dumps({"id": 2, "op": "status"}).encode() + b"\n",
             json.dumps({"id": 3, "op": "reset"}).encode() + b"\n",
             json.dumps({"id": 4, "op": "nope"}).encode() + b"\n"]
    office_kernel.serve_jsonl(iter(lines), sent.append)
    answers = [json.loads(line) for line in sent]
    assert all(line.isascii() for line in sent)
    assert [a["id"] for a in answers] == [1, None, 2, 3, 4]
    assert json.loads(answers[0]["answer"]) == {"ok": True, "result": "á = 1", "fixed": ["x"]}
    assert "unreadable" in json.loads(answers[1]["answer"])["error"]
    assert json.loads(answers[2]["answer"])["result"] == "st"
    assert "boom" in json.loads(answers[3]["answer"])["error"]
    assert "unknown op" in json.loads(answers[4]["answer"])["error"]


FAKE_CHILD = textwrap.dedent('''
    import json, os, sys, time
    mode = sys.argv[1]
    for line in sys.stdin.buffer:
        req = json.loads(line)
        code = req.get("code") or ""
        if code == "die":
            sys.stderr.write("fatal: the fake child died\\n"); sys.stderr.flush()
            os._exit(3)
        if code == "hang" or mode == "hang":
            time.sleep(60)
        answer = {"ok": True, "result": code, "pid": os.getpid(),
                  "env": sorted(os.environ)}
        sys.stdout.write(json.dumps({"id": req["id"], "answer": json.dumps(answer)}) + "\\n")
        sys.stdout.flush()
''')


@pytest.fixture
def fake_child(tmp_path):
    script = tmp_path / "fake_child.py"
    script.write_text(FAKE_CHILD, encoding="utf-8")
    made = []

    def make(mode="echo", timeout=None):
        kernel = office_kernel.KernelChild(command=[sys.executable, str(script), mode],
                                           env=dict(os.environ, **SECRETS), timeout=timeout)
        made.append(kernel)
        return kernel

    yield make
    for kernel in made:
        kernel.stop()


def test_calls_reach_the_child_without_the_hosts_secrets(fake_child):
    kernel = fake_child()
    kernel.start()
    answer = json.loads(kernel.call("exec", "x = 1"))
    assert answer["ok"] and answer["result"] == "x = 1"
    assert not set(SECRETS) & set(answer["env"])
    assert answer["pid"] != os.getpid()
    assert "kernel_restarted" not in answer


def test_a_dead_child_is_restarted_on_the_next_call_and_says_so(fake_child):
    kernel = fake_child()
    first = json.loads(kernel.call("exec", "a"))
    kernel._proc.kill()
    kernel._proc.wait()
    second = json.loads(kernel.call("exec", "b"))
    assert second["ok"] and second["pid"] != first["pid"]
    assert "variables of earlier calls are gone" in second["kernel_restarted"]
    third = json.loads(kernel.call("exec", "c"))
    assert "kernel_restarted" not in third and third["pid"] == second["pid"]


def test_a_child_dying_during_a_call_reports_an_unknown_outcome(fake_child):
    kernel = fake_child()
    answer = json.loads(kernel.call("exec", "die"))
    assert answer["ok"] is False
    assert "exited during the call" in answer["error"] and "UNKNOWN" in answer["error"]
    assert "do not repeat it blindly" in answer["hint"]
    again = json.loads(kernel.call("exec", "after"))
    assert again["ok"] and again["result"] == "after"


def test_a_silent_child_is_stopped_after_the_timeout(fake_child):
    kernel = fake_child(timeout=1)
    kernel.start()
    proc = kernel._proc
    answer = json.loads(kernel.call("exec", "hang"))
    assert answer["ok"] is False and "did not answer within 1s" in answer["error"]
    assert proc.poll() is not None                      # killed, not left behind
    assert json.loads(kernel.call("exec", "next"))["result"] == "next"


def test_stop_ends_the_child(fake_child):
    kernel = fake_child()
    kernel.start()
    proc = kernel._proc
    kernel.stop()
    assert proc.poll() is not None


def test_the_plugin_uses_the_child_not_the_kernel_in_process():
    source = (Path(__file__).resolve().parent.parent / "plugins" / "office-connector"
              / "__init__.py").read_text(encoding="utf-8")
    assert "KernelChild()" in source and "atexit.register(kernel.stop)" in source
    assert "start_com_worker" not in source
    assert "office_kernel.office_exec" not in source
    assert "sys.path.insert" not in source


def test_the_real_child_keeps_its_namespace_and_guard_without_office():
    pytest.importorskip("pythoncom")
    kernel = office_kernel.KernelChild(env=dict(os.environ, **SECRETS))
    try:
        assert json.loads(kernel.call("ping"))["ok"]
        assert json.loads(kernel.call("exec", "x = 21"))["ok"]
        assert json.loads(kernel.call("exec", "x * 2"))["result"] == 42
        leaked = json.loads(kernel.call("exec", "import os\n[k for k in os.environ if k in %r]"
                                        % sorted(SECRETS)))
        assert leaked["ok"] and leaked["result"] == []
        refused = json.loads(kernel.call("exec", "m.Send ()"))
        assert refused["ok"] is False and refused["error"].startswith("refused")
        printed = json.loads(kernel.call("exec", "print('héllo')\ninput_ok = True"))
        assert printed["stdout"] == "héllo\n"
        assert json.loads(kernel.call("reset"))["result"] == "namespace reset"
        gone = json.loads(kernel.call("exec", "x"))
        assert gone["ok"] is False and "NameError" in gone["error"]
    finally:
        kernel.stop()
