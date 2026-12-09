# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""outlook.py compose helpers against fake Outlook objects: what new_mail,
reply and forward return, and the ways a model calls them. No Outlook needed."""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import office  # noqa: E402
import outlook  # noqa: E402


class FakeRecipient:
    def __init__(self, name, address):
        self.Type, self.Name, self.Address, self.Resolved = 1, name, address, True
        self.AddressEntry = None


class FakeRecipients:
    def __init__(self):
        self.items = []

    @property
    def Count(self):
        return len(self.items)

    def Item(self, i):
        return self.items[i - 1]

    def ResolveAll(self):
        return True

    ALIASES = {"Johnny": "john.smith@example.org"}       # resolves like the address book would

    def Add(self, name):
        address = self.ALIASES.get(name) or (
            name if "@" in name else name.lower().replace(" ", ".") + "@example.org")
        self.items.append(FakeRecipient(name, address))
        return self.items[-1]

    def Remove(self, i):
        del self.items[i - 1]


class FakeAttachments(list):
    def Add(self, path):
        self.append(type("A", (), {"FileName": Path(path).name})())


class FakeMail:
    _oleobj_ = object()                 # what outlook._is_com looks for
    Class = 43

    def __init__(self, subject="", body="", sender="Jane Doe"):
        self.Subject, self.Body, self.HTMLBody = subject, body, "<html><body></body></html>"
        self.Recipients, self.Attachments = FakeRecipients(), FakeAttachments()
        self.Sent, self.displayed, self.sent_calls, self.sender = False, False, 0, sender
        self.To = ""

    def Display(self, modal=False):
        self.displayed = True

    def Send(self):
        self.sent_calls += 1

    def Reply(self):
        answer = FakeMail("RE: " + self.Subject)
        answer.Recipients.items.append(FakeRecipient(self.sender, "jane.doe@example.org"))
        return answer

    def ReplyAll(self):
        answer = self.Reply()
        answer.Recipients.items.append(FakeRecipient("John Smith", "john.smith@example.org"))
        return answer

    def Forward(self):
        return FakeMail("FW: " + self.Subject)


class FakeNamespace:
    def __init__(self, items):
        self.items = items

    def GetItemFromID(self, entry_id):
        return self.items[entry_id]


@pytest.fixture
def outlook_app(monkeypatch):
    original = FakeMail("Annual leave", "You have 8 days left.")
    ns = FakeNamespace({"ID-1": original})
    app = type("App", (), {"CreateItem": lambda self, kind: FakeMail(),
                           "GetNamespace": lambda self, name: ns})()
    monkeypatch.setattr(outlook, "_raw_app", lambda: app)
    return original


def test_new_mail_result_is_json_and_says_not_sent(outlook_app):
    m = outlook.new_mail(to="jane.doe@example.org", subject="Leave", body="I will take it.")
    data = json.loads(json.dumps(m))            # what the model did; it used to raise
    assert data["subject"] == "Leave" and data["sent"] is False
    assert data["status"].startswith("NOT sent")
    assert "I will take it." in m.HTMLBody      # attributes still reach the item
    with pytest.raises(office.OfficeError):
        m.Send()                                # and the guard still holds


@pytest.mark.parametrize("call", [
    lambda: outlook.reply("ID-1", body="Thanks."),
    lambda: outlook.reply(entry_id="ID-1", body="Thanks."),
    lambda: outlook.reply({"entry_id": "ID-1", "subject": "Annual leave"}, body="Thanks."),
])
def test_reply_takes_an_entry_id_however_it_is_given(outlook_app, call):
    r = call()
    assert r["subject"] == "RE: Annual leave" and r["recipients"][0]["email"] == "jane.doe@example.org"
    assert r["status"].startswith("NOT sent")


def test_reply_goes_to_everyone_on_the_thread_by_default(outlook_app):
    everyone = outlook.reply("ID-1", body="Thanks.")
    assert [r["email"] for r in everyone["recipients"]] == ["jane.doe@example.org", "john.smith@example.org"]
    sender_only = outlook.reply("ID-1", body="Thanks.", reply_all=False)
    assert [r["email"] for r in sender_only["recipients"]] == ["jane.doe@example.org"]


def test_reply_without_a_message_says_how(outlook_app):
    with pytest.raises(office.OfficeError) as err:
        outlook.reply(body="Thanks.")
    assert "entry_id" in err.value.hint


def test_forward_and_attach_accept_the_composed_result(outlook_app, tmp_path):
    f = outlook.forward(entry_id="ID-1", to="x@example.org", body="FYI.")
    annex = tmp_path / "annex.txt"
    annex.write_text("x", encoding="utf-8")
    assert outlook.add_attachment(f, str(annex)) == ["annex.txt"]
    assert outlook.readback(f)["attachments"] == ["annex.txt"]


def test_add_recipients_to_the_open_draft(outlook_app, monkeypatch):
    m = outlook.new_mail(to="jane.doe@example.org", subject="Report")
    monkeypatch.setattr(outlook, "current_mail", lambda max_chars=300: m)
    r = outlook.add_recipients(cc="John Smith; Mary Major", bcc=["boss@example.org"])
    kinds = [(x["type"], x["email"]) for x in r["recipients"]]
    assert kinds[-3:] == [("cc", "john.smith@example.org"), ("cc", "mary.major@example.org"),
                          ("bcc", "boss@example.org")]
    again = outlook.add_recipients(m, cc="John Smith")          # already there: not twice
    assert len(again["recipients"]) == len(r["recipients"])
    # another spelling that resolves to an address already on it: dropped after resolving
    again = outlook.add_recipients(m, cc="john.smith@example.org ")
    assert len(again["recipients"]) == len(r["recipients"])
    again = outlook.add_recipients(m, cc="MARY.MAJOR@example.org")  # by address, any case
    assert len(again["recipients"]) == len(r["recipients"])
    again = outlook.add_recipients(m, cc="Johnny")              # resolves to John Smith
    assert len(again["recipients"]) == len(r["recipients"])
    with pytest.raises(office.OfficeError):
        again.Send()                                            # still the guarded draft


def test_add_recipients_without_an_open_mail_says_how(outlook_app, monkeypatch):
    monkeypatch.setattr(outlook, "current_mail", lambda max_chars=300: None)
    with pytest.raises(office.OfficeError) as err:
        outlook.add_recipients(cc="John Smith")
    assert "new_mail" in err.value.hint


def test_reply_and_forward_take_cc(outlook_app):
    r = outlook.reply("ID-1", body="Thanks.", cc="Mary Major")
    assert [x["type"] for x in r["recipients"]] == ["to", "to", "cc"]
    f = outlook.forward(entry_id="ID-1", to="x@example.org", cc="Mary Major", body="FYI.")
    assert f.CC == "Mary Major"


def test_add_recipients_is_in_the_exec_namespace():
    assert "add_recipients" in office.OUTLOOK_HELPERS


def test_summary_has_read_and_unread(outlook_app):
    outlook_app.UnRead = True
    row = outlook.summary(outlook_app)
    assert row["unread"] is True and row["read"] is False
