# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""tools/check_public.py: what may not reach this public repository."""
import check_public


def test_repository_is_clean():
    assert check_public.scan_files() == []


def test_denied_names_are_found_without_being_listed():
    # The denylist holds digests only; these are the digests of the probes.
    probes = {check_public._digest(w) for w in ("probe-host", "probe.internal")}
    original = set(check_public.DENIED_DIGESTS)
    check_public.DENIED_DIGESTS |= probes
    try:
        assert check_public.denied_names("url = http://srv.probe.internal:8000/v1") == ["srv.probe.internal"]
        assert check_public.denied_names("provider: probe-host-swap") == ["probe-host-swap"]
        assert check_public.denied_names("PROBE-HOST_LOCAL_URL=1") == ["PROBE-HOST_LOCAL_URL"]
        assert check_public.denied_names("a probe hosting internals") == []
    finally:
        check_public.DENIED_DIGESTS.clear()
        check_public.DENIED_DIGESTS |= original


def test_other_checks():
    found = check_public.scan_text("x", "\n".join([
        "mail me: someone@company.example.org",
        "ok: a@example.com, b@users.noreply.github.com",
        "key = 0123456789abcdef0123456789abcdef",
        "host https://my-resource.openai.azure.com/openai/v1",
        "placeholder https://example-resource.openai.azure.com",
        "lan 10.1.2.3 and 192.168.0.10",
        "token apb_live_abcdef1234567890",
        "guid 12345678-1234-1234-1234-123456789abc",
        "uia ff48dba4-60ef-4201-aa87-54103eef594e",
    ]))
    kinds = [line.split(": ")[1] for line in found]
    assert kinds.count("e-mail address") == 1
    assert "key-like hex" in kinds and "token prefix" in kinds and "GUID" in kinds
    assert kinds.count("Azure resource") == 1          # the placeholder is allowed
    assert kinds.count("private IP") == 2
    assert not any(":9:" in line for line in found)     # a public Windows SDK CLSID


def test_digest_helper_prints_a_line(capsys, monkeypatch):
    monkeypatch.setattr("sys.argv", ["check_public.py", "--digest", "Some-Name"])
    assert check_public.main() == 0
    assert capsys.readouterr().out.strip() == f"sha256:{check_public._digest('some-name')}"


def test_denied_list_comes_from_outside_the_repository(monkeypatch, tmp_path):
    # Nothing in the repository: the list is read from the environment.
    monkeypatch.setattr(check_public, "DENIED_DIGESTS", set())
    monkeypatch.setattr(check_public, "DENIED_FILE", tmp_path / "none")
    monkeypatch.setenv("CHECK_PUBLIC_DENIED", "probe-host\n# a comment\nsha256:" + check_public._digest("other"))
    assert check_public.load_denied()
    assert check_public.denied_names("probe-host and other") == ["probe-host", "other"]


def test_denied_list_from_the_local_file(monkeypatch, tmp_path):
    monkeypatch.setattr(check_public, "DENIED_DIGESTS", set())
    monkeypatch.delenv("CHECK_PUBLIC_DENIED", raising=False)
    local = tmp_path / "check_public_denied"
    local.write_text("probe-host\n", encoding="utf-8")
    monkeypatch.setattr(check_public, "DENIED_FILE", local)
    assert check_public.load_denied()
    assert check_public.denied_names("x.probe-host") == ["x.probe-host"]


def test_required_list_missing_is_an_error(monkeypatch, tmp_path):
    monkeypatch.setattr(check_public, "DENIED_DIGESTS", set())
    monkeypatch.setattr(check_public, "DENIED_FILE", tmp_path / "none")
    monkeypatch.delenv("CHECK_PUBLIC_DENIED", raising=False)
    monkeypatch.setenv("CHECK_PUBLIC_REQUIRE_DENIED", "1")
    monkeypatch.setattr("sys.argv", ["check_public.py"])
    assert check_public.main() == 2


def test_action_pinned_to_a_commit_is_not_a_key():
    pin = "      - uses: actions/checkout@" + "ab" * 20 + "  # v5"
    assert check_public.scan_text("ci.yml", pin) == []
    assert check_public.scan_text("x", "token = " + "ab" * 20) != []


def test_dependabot_messages_are_checked_for_internal_names_only(monkeypatch):
    class Done:
        def __init__(self, stdout):
            self.stdout = stdout

    message = "Bumps actions/checkout from " + "ab" * 20 + ".\nsupport@github.com\nsee probe-host\n"
    log = "c0ffee0\0dependabot[bot] <" + check_public.DEPENDABOT + ">\0GitHub <noreply@github.com>\n"
    monkeypatch.setattr(check_public.subprocess, "run",
                        lambda args, **kw: Done(log if "--format=%h%x00%an <%ae>%x00%cn <%ce>" in args else message))
    monkeypatch.setattr(check_public, "DENIED_DIGESTS", {check_public._digest("probe-host")})
    assert check_public.scan_commits("a..b") == ["commit c0ffee0 message:3: internal name: probe-host"]
