# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""The command line's warm daemon (office.py exec --warm): a request is sent
once and never again, the token check, the port, the frame size and
daemon.json's ownership. No Office needed: a fake daemon stands in."""
import json
import socket
import sys
import threading
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402


class FakeDaemon:
    """Listens on 127.0.0.1 and records every frame. `answer` is what it
    sends back for each request; None means it never answers (a call that
    runs past the client's timeout)."""

    def __init__(self, answers):
        self.answers = list(answers)
        self.received = []
        self.srv = socket.socket()
        self.srv.bind(("127.0.0.1", 0))
        self.srv.listen(5)
        self.port = self.srv.getsockname()[1]
        self.held = []
        self.thread = threading.Thread(target=self._serve, daemon=True)
        self.thread.start()

    def _serve(self):
        while True:
            try:
                conn, _ = self.srv.accept()
            except OSError:
                return
            frame = office._read_frame(conn)
            self.received.append(json.loads(frame))
            answer = self.answers.pop(0) if self.answers else {"ok": True}
            if answer is None:
                self.held.append(conn)        # keep it open, say nothing
                continue
            conn.sendall((json.dumps(answer) + "\n").encode())
            conn.close()

    def close(self):
        self.srv.close()
        for conn in self.held:
            conn.close()


@pytest.fixture
def info_path(tmp_path, monkeypatch):
    path = tmp_path / "daemon.json"
    monkeypatch.setattr(office, "INFO_PATH", str(path))
    return path


@pytest.fixture
def no_spawn(monkeypatch):
    spawned = []
    import subprocess
    monkeypatch.setattr(subprocess, "Popen", lambda *a, **k: spawned.append(a))
    return spawned


def _point_at(info_path, daemon, token="t0k"):
    info_path.write_text(json.dumps({"port": daemon.port, "token": token, "pid": 1}))


def test_a_request_without_an_answer_is_never_sent_again(info_path, no_spawn, monkeypatch):
    daemon = FakeDaemon([None])
    _point_at(info_path, daemon)
    monkeypatch.setattr(office, "REQUEST_TIMEOUT_SECONDS", 0.5)
    try:
        resp = office.daemon_request({"op": "exec", "code": "doc.Content.InsertAfter('x')"})
    finally:
        daemon.close()
    assert resp["ok"] is False
    assert "UNKNOWN" in resp["error"]
    assert "do not send the same code again" in resp["hint"]
    assert len(daemon.received) == 1            # exactly once
    assert no_spawn == []                       # and no second daemon for it


def test_a_daemon_that_closes_without_answering_is_not_resent(info_path, no_spawn, monkeypatch):
    class Closer(FakeDaemon):
        def _serve(self):
            conn, _ = self.srv.accept()
            self.received.append(json.loads(office._read_frame(conn)))
            conn.close()

    daemon = Closer([])
    _point_at(info_path, daemon)
    try:
        resp = office.daemon_request({"op": "exec", "code": "1"})
    finally:
        daemon.close()
    assert "UNKNOWN" in resp["error"]
    assert len(daemon.received) == 1
    assert no_spawn == []


def test_a_stale_daemon_answer_is_resent_once(info_path, no_spawn, monkeypatch):
    # The daemon checks staleness BEFORE running anything, so this is the one
    # answer after which sending again is safe.
    daemon = FakeDaemon([{"ok": False, "_stale": True}, {"ok": True, "result": 2}])
    _point_at(info_path, daemon)
    monkeypatch.setattr("time.sleep", lambda s: None)
    try:
        resp = office.daemon_request({"op": "exec", "code": "1+1"})
    finally:
        daemon.close()
    assert resp == {"ok": True, "result": 2}
    assert len(daemon.received) == 2


def test_no_daemon_running_is_not_sent(info_path):
    with pytest.raises(office._NotSent):
        office._try_request({"op": "ping"})
    info_path.write_text("{not json")
    with pytest.raises(office._NotSent):
        office._try_request({"op": "ping"})


def test_token_check_is_constant_time_and_strict():
    assert office._token_ok("abc", "abc")
    assert not office._token_ok("abd", "abc")
    assert not office._token_ok(None, "abc")
    assert not office._token_ok(123, "abc")
    import inspect
    assert "compare_digest" in inspect.getsource(office._token_ok)


def test_frames_are_capped(monkeypatch):
    class Endless:
        def recv(self, n):
            return b"x" * n

    monkeypatch.setattr(office, "MAX_FRAME_BYTES", 200_000)
    with pytest.raises(ValueError, match="frame larger"):
        office._read_frame(Endless())


@pytest.mark.skipif(not hasattr(socket, "SO_EXCLUSIVEADDRUSE"), reason="Windows only")
def test_the_daemon_port_is_bound_exclusively():
    srv = office._exclusive_listener()
    try:
        assert srv.getsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE) == 1
        assert srv.getsockname()[0] == "127.0.0.1"
    finally:
        srv.close()


def test_daemon_json_is_removed_only_when_it_is_ours(info_path):
    info_path.write_text(json.dumps({"port": 1, "token": "newer", "pid": 999}))
    assert office._remove_info_if_ours(1234, "mine") is False
    assert info_path.exists()                   # another daemon's file stays
    info_path.write_text(json.dumps({"port": 1, "token": "mine", "pid": 999}))
    assert office._remove_info_if_ours(1234, "mine") is False   # pid differs
    assert info_path.exists()
    info_path.write_text(json.dumps({"port": 1, "token": "mine", "pid": 1234}))
    assert office._remove_info_if_ours(1234, "mine") is True
    assert not info_path.exists()
