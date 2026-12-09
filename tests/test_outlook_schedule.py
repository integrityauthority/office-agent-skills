# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Meeting organisation in outlook.py against fake Outlook objects: free/busy
parsing, common free times, rooms, the description rebuilt in Word, and the
date literal Outlook's Restrict actually understands. No Outlook needed."""
import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "office-live" / "scripts"))
import outlook  # noqa: E402

MONDAY = dt.datetime(2099, 11, 30)          # a Monday, safely in the future
assert MONDAY.weekday() == 0

WORKHOURS_XML = """<?xml version="1.0" encoding="utf-8"?>
<Root xmlns="WorkingHours.xsd"><WorkHoursVersion1>
<TimeZone><Bias>-60</Bias><Name>Central Europe Standard Time</Name></TimeZone>
<TimeSlot><Start>08:00:00</Start><End>17:00:00</End></TimeSlot>
<WorkDays>Monday Tuesday Wednesday Thursday Friday</WorkDays>
</WorkHoursVersion1></Root>"""


# ------------------------------------------------------------ date literal ---

@pytest.mark.parametrize("windows, expected", [
    ("dd/MM/yyyy", "%d/%m/%Y"),
    ("yyyy. MM. dd.", "%Y. %m. %d."),
    ("M/d/yy", "%m/%d/%y"),
    ("dd'.'MM'.'yyyy", "%d.%m.%Y"),
])
def test_short_date_pattern_becomes_strftime(windows, expected):
    assert outlook._strftime_pattern(windows) == expected


def test_jet_date_follows_the_user_short_date(monkeypatch):
    # '2026-12-01' was read as 12 January on a dd/MM/yyyy machine
    monkeypatch.setattr(outlook, "_SHORT_DATE", ["%d/%m/%Y"])
    assert outlook._jet_date("2026-12-01 09:30") == "01/12/2026 09:30"


# ----------------------------------------------------------- working hours ---

def test_workhours_xml_is_parsed():
    assert outlook._parse_workhours(WORKHOURS_XML.encode("utf-8")) == {
        "start": "08:00", "end": "17:00", "days": [0, 1, 2, 3, 4]}


def test_workhours_without_a_slot_is_none():
    assert outlook._parse_workhours("<Root/>") is None


# --------------------------------------------------------------- free/busy ---

def fb_day(*spans, interval=30, code="2"):
    """One day of free/busy at `interval` minutes, with `code` over each
    (start, end) span of "HH:MM" strings."""
    chars = ["0"] * (24 * 60 // interval)
    for a, b, *c in spans:
        for i in range(outlook._minutes(a) // interval, outlook._minutes(b) // interval):
            chars[i] = c[0] if c else code
    return "".join(chars)


def test_blocks_are_merged_and_labelled():
    fb = fb_day(("09:00", "10:00"), ("10:00", "10:30", "1"), ("14:00", "15:00", "3"))
    blocks = outlook._fb_blocks(fb, MONDAY, 30, MONDAY, MONDAY + dt.timedelta(days=1))
    assert blocks == [
        {"start": "2099-11-30 09:00", "end": "2099-11-30 10:00", "status": "busy"},
        {"start": "2099-11-30 10:00", "end": "2099-11-30 10:30", "status": "tentative"},
        {"start": "2099-11-30 14:00", "end": "2099-11-30 15:00", "status": "out_of_office"},
    ]


def test_worst_status_in_a_slot_wins_and_beyond_the_data_is_unknown():
    fb = fb_day(("09:30", "10:00", "1"), ("10:00", "10:30", "2"))
    at = lambda h, m: MONDAY.replace(hour=h, minute=m)  # noqa: E731
    assert outlook._fb_worst(fb, MONDAY, 30, at(9, 0), at(10, 0)) == "1"
    assert outlook._fb_worst(fb, MONDAY, 30, at(9, 0), at(11, 0)) == "2"
    assert outlook._fb_worst(fb, MONDAY, 30, at(11, 0), at(12, 0)) == "0"
    assert outlook._fb_worst(fb, MONDAY, 30, MONDAY + dt.timedelta(days=2),
                             MONDAY + dt.timedelta(days=2, hours=1)) == "?"


def test_a_day_mostly_out_of_office_is_an_away_day():
    hours = {"start": "08:00", "end": "16:00", "days": [0, 1, 2, 3, 4]}
    fb = fb_day(("08:00", "16:00", "3")) + fb_day(("08:00", "10:00", "3"))
    assert outlook._away_days(fb, MONDAY, 30, MONDAY, MONDAY + dt.timedelta(days=2),
                              hours) == ["2099-11-30"]


# --------------------------------------------------- find_meeting_times ---

class FakeRecipient:
    def __init__(self, name, email, fb):
        self.Name, self.email, self.fb = name, email, fb
        self.AddressEntry = self
        self.Address = email

    def Resolve(self):
        return self.fb is not None

    def GetExchangeUser(self):
        return type("U", (), {"PrimarySmtpAddress": self.email})()

    def FreeBusy(self, when, interval, complete):
        assert when.hour == 12, "the date goes at noon, so no shift moves the day"
        # like Exchange: the string starts at midnight of the date asked for
        skip = (when.replace(tzinfo=None).date() - MONDAY.date()).days
        return self.fb[skip * (24 * 60 // interval):]


class FakeMe(FakeRecipient):
    """The current user: free/busy comes from its AddressEntry.GetFreeBusy."""

    def __init__(self, fb):
        super().__init__("Me", "me@example.org", fb)

    def GetFreeBusy(self, when, interval, complete):
        return self.FreeBusy(when, interval, complete)


class FakeNs:
    def __init__(self, people, me_fb):
        self.people = people
        self.CurrentUser = FakeMe(me_fb)

    def CreateRecipient(self, name):
        return self.people.get(name) or FakeRecipient(name, None, None)


@pytest.fixture
def calendars(monkeypatch):
    week = lambda *days: "".join(days) + "0" * (24 * 60 // 15) * 30  # noqa: E731
    free = fb_day(interval=15)
    people = {
        "John Smith": FakeRecipient("John Smith", "john@example.org", week(
            fb_day(("08:00", "12:00"), interval=15), fb_day(("08:00", "16:30", "3"), interval=15),
            free, free, free)),
        "Jane Doe": FakeRecipient("Jane Doe", "jane@example.org", week(
            fb_day(("13:00", "16:30"), interval=15), free,
            fb_day(("08:00", "09:00"), ("09:00", "10:00", "4"), interval=15), free, free)),
    }
    rooms = {
        "room8@example.org": FakeRecipient("Room 8", "room8@example.org", week(
            fb_day(("12:00", "13:00"), interval=15), free, free, free, free)),
        "large.hall@example.org": FakeRecipient("Large Hall", "large.hall@example.org", week(free)),
    }
    ns = FakeNs({**people, **rooms}, week(free, free, free, free, free))
    monkeypatch.setattr(outlook, "_raw_ns", lambda: ns)
    monkeypatch.setattr(outlook, "working_hours", lambda: {
        "start": "08:00", "end": "16:30", "days": [0, 1, 2, 3, 4], "source": "test"})
    monkeypatch.setattr(outlook, "_all_rooms", lambda: [
        {"name": "Large Hall", "email": "large.hall@example.org", "capacity": 30},
        {"name": "Room 8", "email": "room8@example.org", "capacity": 8},
        {"name": "Small Room", "email": "small.room@example.org", "capacity": 2},
        {"name": "Office", "email": "office@example.org", "capacity": None}])
    return ns


def test_slots_suit_everyone_and_carry_the_smallest_free_room(calendars):
    r = outlook.find_meeting_times(["John Smith", "Jane Doe"], minutes=60,
                                   start=MONDAY, days=5, room=True, limit=4)
    assert r["unresolved"] == [] and r["room_capacity"] == 3
    first = r["slots"][0]
    # Monday: Smith busy until 12, Doe from 13 -> 12:00 is the only hour
    assert (first["start"], first["end"]) == ("2099-11-30 12:00", "2099-11-30 13:00")
    assert first["conflicts"] == []
    # Room 8 (8) is booked at 12, so the next smallest that fits is offered
    assert [room["name"] for room in first["rooms"]] == ["Large Hall"]
    days = [s["start"][:10] for s in r["slots"]]
    assert "2099-12-01" not in days           # Smith is out of office all Tuesday
    assert len(set(days)) == len(days)        # one per day before a second
    smith = next(p for p in r["people"] if p["name"] == "John Smith")
    assert smith["away_days"] == ["2099-12-01"]


def test_working_elsewhere_is_free_but_named(calendars):
    r = outlook.find_meeting_times(["Jane Doe"], minutes=60, start=MONDAY + dt.timedelta(days=2),
                                   days=1, limit=10, include_me=False)
    nine = next(s for s in r["slots"] if s["start"].endswith("09:00"))
    assert nine["conflicts"] == [] and nine["remote"] == ["Jane Doe"]
    assert not any(s["start"].endswith("08:00") for s in r["slots"])


def test_unresolved_names_are_reported_not_guessed(calendars):
    r = outlook.find_meeting_times(["Smith?", "Jane Doe"], start=MONDAY, days=1)
    assert r["unresolved"] == ["Smith?"]
    assert "did not resolve" in r["note"]


def test_no_common_time_returns_the_least_bad_with_conflicts_named(calendars):
    r = outlook.find_meeting_times(["John Smith"], minutes=240, start=MONDAY, days=1,
                                   include_me=False, hours=("08:00", "12:00"))
    assert "no time suits everyone" in r["note"]
    assert r["slots"][0]["conflicts"] == [{"name": "John Smith", "status": "busy"}]


def test_find_rooms_by_capacity_and_free(calendars):
    rows = outlook.find_rooms(min_capacity=8, start=MONDAY.replace(hour=12), minutes=60)
    assert [(r["name"], r["free"]) for r in rows] == [("Room 8", False), ("Large Hall", True)]
    assert [r["name"] for r in outlook.find_rooms()][-1] == "Office"   # no capacity: last


# ------------------------------------------------------------- description ---

def test_html_becomes_paragraphs_lists_and_links():
    blocks = outlook._html_blocks(
        '<p>Agenda:</p><ul><li>first <b>point</b></li><li>second</li></ul>'
        '<p>See <a href="https://example.org/doc">the memo</a>.<br>Thanks</p>'
        '<ol><li>one</li></ol>')
    assert [(b["list"], "".join(r[0] for r in b["runs"])) for b in blocks] == [
        (None, "Agenda:"), ("ul", "first point"), ("ul", "second"),
        (None, "See the memo.\vThanks"), ("ol", "one")]
    runs = blocks[1]["runs"]
    assert runs[1] == ("point", frozenset({"b"}), None)
    assert ("the memo", frozenset(), "https://example.org/doc") in blocks[3]["runs"]


class FakeRange:
    def __init__(self, doc, a, b):
        self.doc, self.a, self.b = doc, a, b
        self.Font = type("F", (), {})()
        self.ListFormat = self

    def InsertBefore(self, text):
        self.doc.text = self.doc.text[:self.a] + text + self.doc.text[self.a:]

    def ApplyBulletDefault(self):
        self.doc.lists.append(("ul", self.doc.text[self.a:self.b]))

    def ApplyNumberDefault(self):
        self.doc.lists.append(("ol", self.doc.text[self.a:self.b]))


class FakeDoc:
    """Text plus a hyperlink that, like Word's field code, adds characters."""

    def __init__(self):
        self.text, self.lists, self.links = "\r", [], []
        self.Hyperlinks = self

    def Range(self, a, b):
        return FakeRange(self, a, b)

    @property
    def Content(self):
        return type("C", (), {"End": len(self.text)})()

    def Add(self, rng, href):
        self.links.append((self.text[rng.a:rng.b], href))
        self.text = self.text[:rng.a] + "{FIELD}" + self.text[rng.a:]


def test_blocks_written_to_word_keep_every_offset_valid():
    doc = FakeDoc()
    outlook._blocks_to_word(doc, outlook._html_blocks(
        '<p><a href="https://a.example">first</a> and <a href="https://b.example">second</a></p>'
        '<ul><li>x</li><li>y</li></ul>'))
    assert doc.links == [("second", "https://b.example"), ("first", "https://a.example")]
    assert doc.lists == [("ul", "x\ry\r")]
    assert doc.text.endswith("\r\r")          # the editor's own paragraph stays below


# --------------------------------------------------------- new_appointment ---

class FakeAppointment:
    _oleobj_ = object()
    Class = 26

    def __init__(self):
        self.Subject = self.Location = self.Body = ""
        self.EntryID, self.MeetingStatus = "", 0
        self.Recipients = FakeApptRecipients(self)
        self.doc = FakeDoc()
        self.GetInspector = type("I", (), {"WordEditor": self.doc})()

    def Display(self, modal=False):
        rooms = [r.Name for r in self.Recipients.items if r.Type == 3]
        if rooms:                       # Outlook fills Location from a room
            self.Location = "; ".join(rooms)


class FakeApptRecipient:
    def __init__(self, name):
        self.Name, self.Address, self.Type, self.Resolved = name, name, 1, True
        self.AddressEntry = None


class FakeApptRecipients:
    def __init__(self, item):
        self.items = []

    @property
    def Count(self):
        return len(self.items)

    def Item(self, i):
        return self.items[i - 1]

    def Add(self, name):
        self.items.append(FakeApptRecipient(name))
        return self.items[-1]

    def ResolveAll(self):
        return True


def test_new_meeting_invites_the_room_as_resource_and_says_not_sent(monkeypatch):
    item = FakeAppointment()
    monkeypatch.setattr(outlook, "_raw_app", lambda: type("A", (), {"CreateItem": lambda s, k: item})())
    monkeypatch.setattr(outlook, "_add_teams", lambda raw: setattr(raw, "Body", raw.Body +
                        " https://teams.microsoft.com/l/meetup-join/x") or "added by the Teams add-in")
    m = outlook.new_appointment("Kick-off", "2099-12-01 10:00", attendees=["John Smith"],
                                room={"name": "Room 8", "email": "room8@example.org", "capacity": 8},
                                teams=True, html="<p>Agenda</p>")
    assert [(r["type"], r["name"]) for r in m["recipients"]] == [
        ("required", "John Smith"), ("resource", "room8@example.org")]
    assert m["location"] == "room8@example.org"          # Outlook's own, not doubled
    assert m["teams"] is True and m["status"].startswith("NOT sent")
    assert m["description"] == "formatted" and item.doc.text.startswith("Agenda\r")


def test_teams_that_did_not_land_is_said_plainly(monkeypatch):
    item = FakeAppointment()
    monkeypatch.setattr(outlook, "_raw_app", lambda: type("A", (), {"CreateItem": lambda s, k: item})())
    monkeypatch.setattr(outlook, "_add_teams", lambda raw: "not added: no Teams meeting button")
    m = outlook.new_appointment("Kick-off", "2099-12-01 10:00", attendees=["x"], teams=True)
    assert m["teams"] is False and "Teams link NOT added" in m["status"]
