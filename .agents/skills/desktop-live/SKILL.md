---
name: desktop-live
description: Act on Windows desktop windows in one call each — bring a window to the front, lay windows out with the agent's own window on the left and the work on the right, and move the real, visible mouse to click, scroll or press keys, then report whether the window changed. Use with computer_use when a click fails with foreground_unavailable or lands in the wrong window, when an app has several windows (ambiguous_window_target), for a demo or recording where viewers should see the pointer move, and to arrange windows beside the agent. Do NOT use to type text (office-live writes Office documents; type with computer_use), to read a screen (capture with computer_use), or on macOS or Linux.
license: MIT
compatibility: Windows 10 or 11 with Python 3.10+. Standard library only.
metadata:
  version: "1.0.0"
  author: Integritás Hatóság
---

# desktop-live

`scripts/winctl.py` does the parts of desktop control that cost an agent the
most round trips: getting a window in front, putting it where the user can
see it, and clicking in it with the real pointer. Each command is one
`terminal` call and prints one JSON line.

```bash
W="${HERMES_SKILL_DIR}/scripts/winctl.py"      # or the path this skill is installed at
python "$W" windows --app msedge.exe           # window_id, title, rect, foreground
python "$W" layout                             # the agent's window to the left
python "$W" place "Lezárt vizsgálatok"         # that window to the right of it, in front
python "$W" click 15865618 --bounds 837,678,113,26 --wait-change 5
python "$W" scroll 15865618 --down 5
python "$W" key 15865618 alt+left --wait-change 3
```

`WINDOW` is the `window_id` a computer_use capture or `windows` gives (a
window handle), or a piece of the window's title.

## How it fits with computer_use

- **See with computer_use, act with winctl** when the window is not the
  foreground one. `capture` (`mode: "som"`) gives each element's `bounds` as
  `[x, y, w, h]` in screen pixels; pass them as `--bounds x,y,w,h` and winctl
  clicks the centre. The two use the same pixels at any display scaling.
- One call does what took five: it brings the window forward (Windows refuses
  a plain request while another program holds the foreground; winctl uses the
  Alt-key allowance and an attached input queue, then checks), glides the
  pointer there so it can be followed on screen, clicks, and with
  `--wait-change` reports `"changed": true` and the new title when the page
  or window changed.
- `"changed": false` means nothing visible happened: capture again before
  clicking again. Do not click the same spot twice blind.
- An element that is off-screen: `scroll` first, capture, then click.
- Bounds are only good for the capture they came from. After a scroll, a page
  change or a window move, capture again. A point outside the window is
  refused with `"error"`, and nothing is clicked.

## Layout: the agent on the left, the work on the right

`layout` keeps the agent's own window (title `Hermes` by default, `--agent`
for another) on the left: where it already sits there, its width stays;
otherwise it gets 37.5% of the screen (`--frac`). `place WINDOW` puts a window
in the rest of the screen and brings it in front (`--side left|full`,
`--no-front`). A maximized window is restored first.

For a demo: `layout` once at the start, then `place` each window as it opens
(a document, a browser window, a mail draft), so the conversation stays in
view the whole time.

## Commands

| Command | What it does |
| --- | --- |
| `windows [--app EXE] [--title TEXT]` | Visible top-level windows, front first. |
| `front WINDOW` | Brings it to the front; `"front": false` says who holds it. |
| `layout [--agent TITLE] [--frac F]` | The agent's window on the left; prints the area to its right. |
| `place WINDOW [--side right\|left\|full]` | Moves and sizes a window beside the agent's, in front. |
| `click WINDOW --bounds X,Y,W,H \| --at X,Y` | Glides there and clicks; `--double`, `--right`, `--wait-change SEC`, `--glide SEC`. |
| `scroll WINDOW --down N \| --up N [--at X,Y]` | Glides over the window and turns the wheel N notches. |
| `key WINDOW KEYS [--wait-change SEC]` | `alt+left`, `ctrl+f`, `pagedown`, `enter`, `f5`, letters and digits. |

## Rules

- Typing text is not here: Office text goes through office-live, and other
  text through computer_use `type`, so accents arrive intact.
- Click only what the user asked for. A link in a page may submit, send or
  buy; confirm with the user before such a click as with any other tool.
- The pointer is the user's: winctl moves it. Say so before a series of
  clicks while the user is working.
