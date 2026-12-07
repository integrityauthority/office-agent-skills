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


def test_cli_reports_an_unknown_window_as_json(capsys):
    assert winctl.main(["front", "no window has this title 7f3a"]) == 3
    out = capsys.readouterr().out
    assert '"ok": false' in out and "no visible window" in out
