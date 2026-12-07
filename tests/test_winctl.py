"""desktop-live's winctl.py: the arithmetic and parsing, without touching the desktop."""
import sys
from pathlib import Path

import pytest

if sys.platform != "win32":
    pytest.skip("winctl.py is Windows-only", allow_module_level=True)

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / ".agents" / "skills" / "desktop-live" / "scripts"))
import winctl  # noqa: E402


def test_bounds_from_a_capture_click_the_centre():
    assert winctl.bounds_center("837,678,113,26") == (894, 691)
    assert winctl.bounds_center("[837, 678, 113, 26]") == (894, 691)
    with pytest.raises(ValueError):
        winctl.bounds_center("837,678")


def test_points_take_commas_or_spaces():
    assert winctl.parse_point("905,700") == (905, 700)
    assert winctl.parse_point("905 700") == (905, 700)
    with pytest.raises(ValueError):
        winctl.parse_point("905")


def test_split_area_gives_the_agent_the_left_share():
    left, right = winctl.split_area((0, 0, 1920, 1152), 0.375)
    assert left == (0, 0, 720, 1152)
    assert right == (720, 0, 1200, 1152)


def test_glide_eases_in_and_ends_on_target():
    path = winctl.glide_path((0, 0), (100, 50), 10)
    assert path[-1] == (100, 50)
    steps = [b[0] - a[0] for a, b in zip([(0, 0)] + path, path)]
    assert steps[0] < steps[4] and steps[-1] < steps[4]      # slow, fast, slow


def test_keys_parse_combinations_and_reject_unknown_names():
    assert winctl.parse_keys("alt+left") == [0x12, 0x25]
    assert winctl.parse_keys("ctrl+F") == [0x11, ord("F")]
    assert winctl.parse_keys("pagedown") == [0x22]
    with pytest.raises(ValueError):
        winctl.parse_keys("hyper+x")


def test_inside_is_half_open():
    assert winctl.inside((10, 10), (10, 10, 20, 20))
    assert not winctl.inside((20, 15), (10, 10, 20, 20))


def test_fold_ignores_case_and_accents():
    assert winctl.uia.fold("Tovább  az ELSŐ") == "tovabb az elso"
    assert winctl.uia.fold("tovabb") in winctl.uia.fold("Tovább a részletekhez")


def test_clean_drops_icon_glyphs_and_caps_length():
    assert winctl.clean(" Welcome​") == "Welcome"
    assert winctl.clean("a" * 150, 10) == "a" * 9 + "…"


def _hit(role, name, x, y, on=True):
    return {"role": role, "name": name, "bounds": [x, y, 80, 20], "on_screen": on}


PAGE = [740, 114, 1170, 1030]          # a web page below the browser's tab strip


def test_rank_puts_the_page_before_the_browser_and_exact_before_partial():
    tab = _hit("tabitem", "Lenti link - Edge", 800, 10)
    below = _hit("link", "Lenti részletek", 760, 2800, on=False)     # further down the page
    assert winctl.rank([tab, below], "lenti", winctl.uia.CLICKABLE, PAGE)[0] is below
    partial = _hit("link", "Tovább a részletekhez", 760, 300)
    exact = _hit("link", "Tovább", 760, 600)
    assert winctl.rank([partial, exact], "tovabb", winctl.uia.CLICKABLE, PAGE)[0] is exact


def test_rank_keeps_reading_order_and_prefers_clickable_roles():
    text = _hit("text", "Tovább", 760, 200)
    link = _hit("link", "Tovább", 760, 400)
    first = _hit("link", "Tovább", 900, 400)
    assert winctl.rank([first, text, link], "Tovább", winctl.uia.CLICKABLE) == [link, first, text]


def test_chrome_is_on_screen_outside_the_page():
    assert winctl.is_chrome(_hit("button", "Back", 760, 60), PAGE)
    assert not winctl.is_chrome(_hit("link", "Fent", 760, -400, on=False), PAGE)   # scrolled past
    assert not winctl.is_chrome(_hit("link", "Tovább", 760, 500), PAGE)


def test_read_lines_dedupes_and_respects_the_budget():
    hits = [_hit("text", "Lezárt vizsgálatok", 760, 150), _hit("link", "Tovább", 760, 300),
            _hit("link", "Tovább", 760, 300), _hit("link", "Rejtett", 760, 3000, on=False),
            _hit("pane", "Keret", 740, 114)]
    lines, more = winctl.read_lines(hits, limit=10, chars=1000)
    assert lines == ["Lezárt vizsgálatok", "[link] Tovább"] and more == 0
    lines, more = winctl.read_lines(hits, limit=1, chars=1000)
    assert lines == ["Lezárt vizsgálatok"] and more == 1


def test_typing_sends_utf16_units_so_accents_survive():
    assert winctl.utf16_units("ő") == [0x0151]
    assert winctl.utf16_units("a\r\nb") == [0x61, 0x0A, 0x62]
    assert len(winctl.utf16_units("😀")) == 2          # a surrogate pair


def test_a_busy_user_is_waited_for_then_asked(monkeypatch):
    monkeypatch.setattr(winctl, "wait_idle", lambda **_: None)
    monkeypatch.setattr(winctl, "nudge_agent", lambda *_: True)
    calls = []

    def busy(_args):
        calls.append(1)
        raise winctl.UserActive("the user moved the mouse")

    out = winctl._after_user(type("A", (), {"fn": staticmethod(busy)})())
    assert calls == [1] and out["blocked_by_user"] and out["ask_user"] and not out["ok"]
    done = winctl._after_user(type("A", (), {"fn": staticmethod(lambda _a: {"ok": True})})())
    assert done == {"ok": True}                                  # the retry went through


def test_cli_reports_an_unknown_window_as_json(capsys):
    assert winctl.main(["front", "no window has this title 7f3a"]) == 3
    out = capsys.readouterr().out
    assert '"ok": false' in out and "no visible window" in out


class _FakeElement(winctl.uia.Element):
    """An element whose patterns are a dict: which calls succeed."""

    def __init__(self, role, works):
        self.ptr, self._role, self.works, self.tried = 0, role, works, []

    role = property(lambda self: self._role)

    def _use(self, pattern_id, index, argtypes=(), *args):
        self.tried.append(pattern_id)
        return pattern_id in self.works


def test_act_prefers_default_action_in_browsers_and_falls_back():
    u = winctl.uia
    box = _FakeElement("checkbox", {u.PATTERN_TOGGLE, u.PATTERN_LEGACY})
    assert box.act() == "toggle"
    web = _FakeElement("checkbox", {u.PATTERN_TOGGLE, u.PATTERN_LEGACY})
    assert web.act(web=True) == "legacy"               # Chromium's Toggle would steal the focus
    link = _FakeElement("link", {u.PATTERN_INVOKE})
    assert link.act(web=True) == "invoke" and link.tried == [u.PATTERN_LEGACY, u.PATTERN_INVOKE]
    assert _FakeElement("button", set()).act() is None  # only a real click will do


def test_hits_keep_their_element_but_print_without_it():
    hit = {"role": "link", "name": "Tovább", "bounds": [1, 2, 3, 4], "on_screen": True, "_el": object()}
    assert "_el" not in winctl.public(hit)
    assert "_el" not in winctl._numbered([hit])[0]


def test_back_and_real_are_on_the_command_line():
    p = winctl.build_parser()
    assert p.parse_args(["back", "123"]).fn is winctl.cmd_back
    assert p.parse_args(["click", "123", "--name", "x", "--real"]).real
    assert p.parse_args(["scroll", "123", "--down", "2", "--real"]).real
    assert winctl.uia.fold("Vissza (Alt+Bal nyíl)").startswith(winctl.BACK_NAMES)
