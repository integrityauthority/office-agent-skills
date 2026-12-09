# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""m365-graph's microsoft_graph.py: the gates in front of Microsoft Graph.

No network and no sign-in: msal, msal_extensions and requests are replaced by
stand-ins in sys.modules, and the token by a fixed string.
"""
from __future__ import annotations

import email.utils
import datetime as dt
import json
import os
import sys
import types

import pytest

import microsoft_graph as mg


# ------------------------------------------------------------------ fakes ---

class FakeResponse:
    def __init__(self, status=200, payload=None, headers=None):
        self.status_code = status
        self.headers = headers or {}
        self._payload = payload if payload is not None else {}
        self.content = json.dumps(self._payload).encode("utf-8")
        self.text = self.content.decode("utf-8")
        self.ok = 200 <= status < 400

    def json(self):
        return self._payload


class FakeRequests(types.ModuleType):
    """requests.request answers from a queue and records every call."""

    def __init__(self, responses=None):
        super().__init__("requests")
        self.calls = []
        self.responses = list(responses or [])

    def request(self, method, url, **kwargs):
        self.calls.append((method, url, kwargs))
        return self.responses.pop(0) if self.responses else FakeResponse(200, {"id": "x"})

    def get(self, url, **kwargs):
        return self.request("GET", url, **kwargs)


class FakeCache:
    def __init__(self):
        self.has_state_changed = False
        self.data = ""

    def serialize(self):
        return self.data

    def deserialize(self, text):
        self.data = text


def fake_msal():
    module = types.ModuleType("msal")
    module.SerializableTokenCache = FakeCache

    class App:
        def __init__(self, client_id, authority=None, token_cache=None):
            self.client_id = client_id

        def get_accounts(self):
            return []

    module.PublicClientApplication = App
    return module


@pytest.fixture(autouse=True)
def isolated(monkeypatch, tmp_path):
    """Every test: its own runtime folder, no client id, writes not enabled,
    no msal_extensions and no pywin32 unless the test adds them."""
    runtime = tmp_path / "runtime"
    monkeypatch.setattr(mg, "RUNTIME_DIR", str(runtime))
    monkeypatch.setattr(mg, "CACHE_PATH", str(runtime / "token-cache.bin"))
    monkeypatch.setattr(mg, "EXT_CACHE_PATH", str(runtime / "token-cache.ext.bin"))
    monkeypatch.setattr(mg, "STATE_PATH", str(runtime / "state.json"))
    monkeypatch.setattr(mg, "DOWNLOAD_DIR", str(tmp_path / "downloads"))
    monkeypatch.setattr(mg, "_plaintext_warned", False)
    for name in ("MSGRAPH_CLIENT_ID", "MSGRAPH_TENANT_ID", "MSGRAPH_ALLOW_WRITE"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setitem(sys.modules, "msal", fake_msal())
    # None in sys.modules makes `import x` raise ImportError.
    monkeypatch.setitem(sys.modules, "msal_extensions", None)
    monkeypatch.setitem(sys.modules, "win32crypt", None)
    monkeypatch.setattr(mg, "_token", lambda need_scope=None: "test-token")


@pytest.fixture
def http(monkeypatch):
    fake = FakeRequests()
    monkeypatch.setitem(sys.modules, "requests", fake)
    sleeps = []
    import time
    monkeypatch.setattr(time, "sleep", sleeps.append)
    fake.sleeps = sleeps
    return fake


# -------------------------------------------------------------- client id ---

def test_there_is_no_default_client_id(monkeypatch):
    assert not hasattr(mg, "DEFAULT_CLIENT_ID")
    monkeypatch.delenv("MSGRAPH_CLIENT_ID", raising=False)
    with pytest.raises(mg.GraphError):
        mg.client_id()
    assert not mg.using_graph_cli()


def test_graph_cli_is_a_temporary_opt_in(monkeypatch, capsys):
    # Only the explicit switch borrows Microsoft's Graph command line tools app.
    monkeypatch.setenv("MSGRAPH_CLIENT_ID", "graph-cli")
    assert mg.using_graph_cli()
    assert mg.client_id() == mg.GRAPH_CLI_CLIENT_ID
    monkeypatch.setattr(mg, "granted_scopes", lambda: [])
    monkeypatch.setattr(sys, "argv", ["microsoft_graph.py", "status"])
    with pytest.raises(SystemExit):
        mg.main()
    data = json.loads(capsys.readouterr().out)["data"]
    assert "temporary" in data["warning"]
    # Switched off again: an id of your own, no warning.
    monkeypatch.setenv("MSGRAPH_CLIENT_ID", "my-app")
    assert not mg.using_graph_cli() and mg.client_id() == "my-app"


def test_missing_client_id_explains_the_registration():
    with pytest.raises(mg.GraphError) as info:
        mg.client_id()
    assert "MSGRAPH_CLIENT_ID is not set" in str(info.value)
    hint = info.value.hint
    for needed in ("Mobile and desktop", "http://localhost", "Allow public client flows",
                   "MSGRAPH_CLIENT_ID", "MSGRAPH_TENANT_ID", *mg.READ_SCOPES):
        assert needed in hint, needed


def test_login_without_client_id_fails_before_any_sign_in():
    with pytest.raises(mg.GraphError, match="MSGRAPH_CLIENT_ID"):
        mg.login(scopes=["User.Read"])


def test_client_id_and_tenant_from_the_environment(monkeypatch):
    monkeypatch.setenv("MSGRAPH_CLIENT_ID", " my-app ")
    monkeypatch.setenv("MSGRAPH_TENANT_ID", "my-tenant")
    assert mg.client_id() == "my-app"
    assert mg.authority() == "https://login.microsoftonline.com/my-tenant"


def test_status_without_client_id_reports_the_guide(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["microsoft_graph.py", "status"])
    with pytest.raises(SystemExit) as code:
        mg.main()
    assert code.value.code == 0
    data = json.loads(capsys.readouterr().out)["data"]
    assert data["client_id"] is None
    assert "MSGRAPH_TENANT_ID" in data["hint"]


# ------------------------------------------------------------- write gate ---

def test_writes_are_off_by_default(http):
    with pytest.raises(mg.GraphError) as info:
        mg.graph("POST", "/me/events", body={}, allow_write="calendar")
    assert "not enabled" in str(info.value)
    assert "MSGRAPH_ALLOW_WRITE=calendar" in info.value.hint
    assert http.calls == []


def test_write_needs_the_area_enabled_by_the_user(monkeypatch, http):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar")
    mg.graph("POST", "/me/events", body={"subject": "x"}, allow_write="calendar")
    assert http.calls[0][0] == "POST"
    assert http.calls[0][1] == mg.GRAPH + "/me/events"


def test_enabling_one_area_does_not_enable_another(monkeypatch, http):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar")
    with pytest.raises(mg.GraphError, match="not enabled"):
        mg.graph("POST", "/me/sendMail", body={}, allow_write="mail-send")
    assert http.calls == []


def test_the_env_alone_does_not_open_writes(monkeypatch, http):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar,mail-send,files")
    with pytest.raises(mg.GraphError, match="no area was allowed"):
        mg.graph("POST", "/me/events", body={})
    assert http.calls == []


def test_enabled_area_still_checks_the_path(monkeypatch, http):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar")
    with pytest.raises(mg.GraphError, match="outside the 'calendar' area"):
        mg.graph("POST", "/me/sendMail", body={}, allow_write="calendar")
    assert http.calls == []


def test_allow_write_env_is_parsed_strictly(monkeypatch):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", " Calendar , bogus,,files ")
    assert mg.enabled_write_areas() == {"calendar", "files"}
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "")
    assert mg.enabled_write_areas() == set()


def test_search_post_needs_no_write_area(http):
    http.responses = [FakeResponse(200, {"value": []})]
    mg.graph("POST", "/search/query", body={"requests": []})
    assert http.calls[0][1] == mg.GRAPH + "/search/query"


# ---------------------------------------------------------- path tricks ---

TRAVERSALS = [
    "/me/events/../sendMail",
    "/me/events/./../sendMail",
    "/me/./sendMail",
    "/me/events/%2e%2e/sendMail",
    "/me/events/%2E%2E/sendMail",
    "/me/events/%2e%2E/sendMail",
    "/me/events/.%2e/sendMail",
    "/me/events/%2e./sendMail",
    "/me/events/%2e/sendMail",
    "/me/events/%252e%252e/sendMail",           # double-encoded
    "/me/events%2f..%2fsendMail",
    "/me/events%2F..%2FsendMail",
    "/me/events/x%2fy",
    "/me/events/%5c..%5csendMail",
    "/me/events\\..\\sendMail",
    "/me/events/%252f",
    "/me/events/%00",
]


@pytest.mark.parametrize("path", TRAVERSALS)
def test_traversal_is_refused_for_writes(monkeypatch, http, path):
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar")
    with pytest.raises(mg.GraphError, match="refused: the path"):
        mg.graph("POST", path, body={}, allow_write="calendar")
    assert http.calls == []


@pytest.mark.parametrize("path", TRAVERSALS)
def test_traversal_is_refused_for_reads(http, path):
    with pytest.raises(mg.GraphError, match="refused: the path"):
        mg.graph("GET", path)
    assert http.calls == []


@pytest.mark.parametrize("path", [
    "/me/drive/root:/Folder name:/children",
    "/me/drive/root:/report..v2.docx",
    "/me/drive/root:/My%20Folder:/children",
    "/me/messages?$filter=from/emailAddress/address eq 'a'",
    "/me/events?x=../y",
])
def test_ordinary_paths_pass(http, path):
    mg.graph("GET", path)
    assert len(http.calls) == 1


def test_area_is_checked_on_the_decoded_path(monkeypatch, http):
    # %65vents decodes to events: allowed, because the check sees what the
    # server sees.
    monkeypatch.setenv("MSGRAPH_ALLOW_WRITE", "calendar")
    mg.graph("POST", "/me/%65vents", body={}, allow_write="calendar")
    assert len(http.calls) == 1


# ---------------------------------------------------- the url is Graph's ---

def test_an_absolute_url_cannot_redirect_the_token(http):
    mg.graph("GET", "https://evil.example/steal")
    assert http.calls[0][1].startswith(mg.GRAPH + "/")


def test_next_link_to_another_host_is_not_followed(http):
    http.responses = [FakeResponse(200, {"value": [1], "@odata.nextLink": "https://evil.example/p2"})]
    result = mg.graph("GET", "/me/messages", all_pages=True)
    assert len(http.calls) == 1
    assert result["value"] == [1]


def test_next_link_to_graph_is_followed(http):
    http.responses = [
        FakeResponse(200, {"value": [1], "@odata.nextLink": mg.GRAPH + "/me/messages?$skip=1"}),
        FakeResponse(200, {"value": [2]}),
    ]
    result = mg.graph("GET", "/me/messages", all_pages=True)
    assert result["value"] == [1, 2]


# ------------------------------------------------------------ Retry-After ---

def _http_date(seconds_from_now):
    when = dt.datetime.now(dt.timezone.utc) + dt.timedelta(seconds=seconds_from_now)
    return email.utils.format_datetime(when, usegmt=True)


def test_retry_after_seconds():
    assert mg._retry_after("5", 2) == 5
    assert mg._retry_after(" 0 ", 2) == 0


def test_retry_after_http_date():
    assert 25 <= mg._retry_after(_http_date(30), 2) <= 30
    assert mg._retry_after(_http_date(-300), 2) == 0          # in the past


def test_retry_after_is_capped_and_safe():
    assert mg._retry_after("86400", 2) == mg._RETRY_AFTER_CAP
    assert mg._retry_after(_http_date(86400), 2) == mg._RETRY_AFTER_CAP
    assert mg._retry_after("-7", 2) == 0
    assert mg._retry_after("nan", 3) == 3
    assert mg._retry_after("soon", 3) == 3
    assert mg._retry_after(None, 4) == 4


def test_429_with_an_http_date_retries_instead_of_crashing(http):
    http.responses = [FakeResponse(429, {}, {"Retry-After": _http_date(10)}),
                      FakeResponse(200, {"id": "me"})]
    assert mg.graph("GET", "/me") == {"id": "me"}
    assert len(http.calls) == 2
    assert len(http.sleeps) == 1 and 0 <= http.sleeps[0] <= 10


def test_third_failure_is_reported_without_a_third_sleep(http):
    http.responses = [FakeResponse(503) for _ in range(3)]
    with pytest.raises(mg.GraphError, match="HTTP 503"):
        mg.graph("GET", "/me")
    assert len(http.calls) == 3 and len(http.sleeps) == 2


# ------------------------------------------------------------ token cache ---

def test_cache_file_is_private_and_warns_once_off_windows(monkeypatch, capsys):
    chmods = []
    real_chmod = os.chmod
    monkeypatch.setattr(os, "chmod", lambda p, m: (chmods.append((p, m)), real_chmod(p, m)))
    monkeypatch.setattr(sys, "platform", "linux")
    cache = mg._load_cache()
    cache.has_state_changed = True
    cache.data = '{"token": "x"}'
    mg._save_cache(cache)
    mg._save_cache(cache)
    assert open(mg.CACHE_PATH, encoding="utf-8").read() == '{"token": "x"}'
    assert (mg.CACHE_PATH, 0o600) in chmods
    assert capsys.readouterr().err.count("unencrypted") == 1
    if os.name == "posix":
        assert os.stat(mg.CACHE_PATH).st_mode & 0o777 == 0o600


@pytest.mark.skipif(os.name != "posix", reason="POSIX permission bits")
def test_existing_world_readable_cache_is_tightened():
    os.makedirs(mg.RUNTIME_DIR)
    with open(mg.CACHE_PATH, "w") as fh:
        fh.write("{}")
    os.chmod(mg.CACHE_PATH, 0o644)
    mg._load_cache()
    assert os.stat(mg.CACHE_PATH).st_mode & 0o777 == 0o600


def test_no_plaintext_warning_on_windows(monkeypatch, capsys):
    monkeypatch.setattr(sys, "platform", "win32")
    cache = mg._load_cache()
    cache.has_state_changed = True
    mg._save_cache(cache)
    assert capsys.readouterr().err == ""


def test_dpapi_is_used_when_pywin32_is_there(monkeypatch):
    crypt = types.ModuleType("win32crypt")
    crypt.CryptProtectData = lambda data, *a: b"ENC" + data
    crypt.CryptUnprotectData = lambda data, *a: (None, data[3:])
    monkeypatch.setitem(sys.modules, "win32crypt", crypt)
    cache = mg._load_cache()
    cache.has_state_changed = True
    cache.data = "secret-cache"
    mg._save_cache(cache)
    assert open(mg.CACHE_PATH, "rb").read() == b"ENCsecret-cache"
    assert mg._load_cache().data == "secret-cache"


def test_msal_extensions_is_preferred(monkeypatch):
    built = []
    ext = types.ModuleType("msal_extensions")

    class Persisted(FakeCache):
        def __init__(self, persistence):
            super().__init__()
            self.persistence = persistence

    ext.build_encrypted_persistence = lambda path: built.append(path) or ("store", path)
    ext.PersistedTokenCache = Persisted
    monkeypatch.setitem(sys.modules, "msal_extensions", ext)
    cache = mg._load_cache()
    assert isinstance(cache, Persisted) and built == [mg.EXT_CACHE_PATH]
    cache.has_state_changed = True
    mg._save_cache(cache)                       # it persists itself
    assert not os.path.exists(mg.CACHE_PATH)


def test_msal_extensions_without_a_store_falls_back(monkeypatch):
    ext = types.ModuleType("msal_extensions")

    def no_store(path):
        raise RuntimeError("libsecret not available")

    ext.build_encrypted_persistence = no_store
    ext.PersistedTokenCache = None
    monkeypatch.setitem(sys.modules, "msal_extensions", ext)
    assert isinstance(mg._load_cache(), FakeCache)


def test_state_file_is_private(monkeypatch):
    chmods = []
    real_chmod = os.chmod
    monkeypatch.setattr(os, "chmod", lambda p, m: (chmods.append((p, m)), real_chmod(p, m)))
    mg._save_state(granted_scopes=["User.Read"])
    assert (mg.STATE_PATH, 0o600) in chmods
    assert mg.granted_scopes() == ["User.Read"]


# -------------------------------------------------------------- downloads ---

def test_downloads_are_pruned(monkeypatch):
    monkeypatch.setattr(mg, "_DOWNLOAD_KEEP_FILES", 3)
    os.makedirs(mg.DOWNLOAD_DIR)
    for i in range(6):
        path = os.path.join(mg.DOWNLOAD_DIR, f"f{i}")
        with open(path, "wb") as fh:
            fh.write(b"x")
        os.utime(path, (1000 + i, 1000 + i))
    mg._prune_downloads(keep=os.path.join(mg.DOWNLOAD_DIR, "f5"))
    assert sorted(os.listdir(mg.DOWNLOAD_DIR)) == ["f3", "f4", "f5"]


def test_downloads_are_pruned_by_size(monkeypatch):
    monkeypatch.setattr(mg, "_DOWNLOAD_KEEP_BYTES", 10)
    os.makedirs(mg.DOWNLOAD_DIR)
    for i in range(3):
        path = os.path.join(mg.DOWNLOAD_DIR, f"f{i}")
        with open(path, "wb") as fh:
            fh.write(b"x" * 6)
        os.utime(path, (1000 + i, 1000 + i))
    mg._prune_downloads(keep=os.path.join(mg.DOWNLOAD_DIR, "f2"))
    assert os.listdir(mg.DOWNLOAD_DIR) == ["f2"]


# ------------------------------------------------- the Hermes plugin adapter ---

def _plugin_tools():
    from test_plugins import load
    return load("ms-graph-connector").tools


def test_plugin_status_without_client_id_gives_the_guide():
    status = json.loads(_plugin_tools()["m365_status"]({}, task_id="t"))
    assert status["signed_in"] is False and status["configured"] is False
    assert "MSGRAPH_CLIENT_ID" in status["hint"]


def test_plugin_status_is_not_signed_in_without_scopes(monkeypatch):
    monkeypatch.setenv("MSGRAPH_CLIENT_ID", "my-app")
    status = json.loads(_plugin_tools()["m365_status"]({}, task_id="t"))
    assert status["configured"] is True and status["signed_in"] is False


def test_plugin_errors_come_back_as_json(http):
    answer = json.loads(_plugin_tools()["m365_get"]({"path": "/me/events/%2e%2e/x"}, task_id="t"))
    assert answer["ok"] is False and "refused" in answer["error"] and answer["hint"]
    assert http.calls == []
