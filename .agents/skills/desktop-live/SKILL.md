---
name: desktop-live
description: Act on Windows desktop windows in one call each — find a link, button or field by its name and click it with the real, visible mouse (scrolled into view if needed), read the text on screen without a screenshot, type text with accents intact, scroll, press keys, bring a window to the front and lay windows out with the agent's own window on the left. Use with or instead of computer_use for web pages in the user's own browser and for desktop apps, when a click fails with foreground_unavailable or lands in the wrong window, when an app has several windows (ambiguous_window_target), when a capture's element list is cut off, for a demo where viewers should see the pointer move, and to arrange windows beside the agent. Do NOT use to edit Office documents (office-live does that), for images and charts (capture with computer_use), or on macOS or Linux.
license: MIT
compatibility: Windows 10 or 11 with Python 3.10+. Standard library only.
metadata:
  version: "1.1.0"
  author: Integritás Hatóság
---

# desktop-live

`scripts/winctl.py` does the parts of desktop control that cost an agent the
most round trips: finding the control to click, getting its window in front,
clicking it with the real pointer, and telling whether anything happened.
Each command is one `terminal` call and prints one JSON line.

```bash
W="${HERMES_SKILL_DIR}/scripts/winctl.py"      # or the path this skill is installed at
python "$W" windows --app msedge.exe           # window_id, title, rect, foreground
python "$W" read 15865618                      # the text and controls on screen, as lines
python "$W" click 15865618 --name "Tovább" --wait-change 5
python "$W" type 15865618 "Árvíztűrő tükörfúrógép" --name "Keresés" --enter --wait-change 5
python "$W" scroll 15865618 --down 5
python "$W" key 15865618 alt+left --wait-change 3
```

`WINDOW` is a `window_id` (a window handle, from `windows` or a computer_use
capture) or a piece of the window's title. A title changes when a page
changes: after the first call, use the `window_id`.

## Fewer round trips

The controls come from Windows UI Automation, the interface screen readers
use: every link, button, field, tab and menu item with its name, role and
position, for web pages in Edge or Chrome and for desktop apps alike. No
screenshot is taken, nothing is cut off at 100 elements, and a reply is a few
hundred tokens instead of the 5–8 thousand of a capture.

- **Know what to click → `click --name`.** One call finds it (part of the
  name; case and accents ignored, so `tovabb` finds „Tovább”), scrolls it into
  view when it is further down the page, brings the window forward, glides
  the pointer there and clicks. `--nth 2` takes the second match in reading
  order, `--role link|button|menuitem|tabitem|...` narrows it.
- **Need to know what is there → `read`.** The text and controls on screen,
  top to bottom, as lines (`[link] Tovább`). In a browser only the page, not
  the tabs and toolbar.
- **Several matches or need the positions → `find --name X`.** Returns them
  numbered, with `bounds` and `on_screen`.
- **Images, charts, layout → computer_use `capture`.** Use `mode: "ax"` when
  you only need the elements: it skips the image analysis.
- Chain the steps of one task in one `terminal` call with `&&` and short
  `sleep`s: `click --name … && sleep 2 && scroll … && key … alt+left`. Each
  step stops the chain when it fails.

## Results

- `"changed": true` with `title_after` (given `--wait-change SEC`): the page
  or window changed. `"changed": false`: nothing visible happened; `read`
  before clicking again, never click the same spot twice blind.
- `"target"` names the control that was clicked: check it is the one meant.
- `"error"` with `"hint"`: nothing was done; the hint says what to do next.
## When the user clicks elsewhere

The user using their own computer is normal, not an error. winctl waits for
a pause in their mouse and keyboard use (up to about 8 seconds), tries once
more, and only then gives up, with `"blocked_by_user": true`, an `ask_user`
question, and the agent's taskbar button flashing. That happens when the user
keeps working, closed the window, or keeps another window (a dialog) in front.

- On `ask_user`: stop this task's clicks and ask the user that question in
  their language, once — with `clarify` where it exists (choices like
  "Continue now", "Wait, I'll tell you", "Skip this step"), otherwise as your
  reply. Do not retry in a loop, do not switch to other tools to force it,
  and do not pass `--no-yield` unless the user asked for that.
- A closed window: first `windows` (a page change can open a new window); if
  it is really gone, ask before opening it again.
- Their answer "continue": call again. Things they changed meanwhile (another
  page, a scrolled list) are fine: `--name` finds the control afresh.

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
| `read WINDOW [--limit 80] [--all]` | Text and controls on screen, in reading order. |
| `find WINDOW --name TEXT [--role R] [--all]` | Matching controls with `bounds`, page before browser chrome. |
| `click WINDOW --name TEXT [--role R] [--nth N]` | Finds, scrolls into view, glides there, clicks. |
| `click WINDOW --bounds X,Y,W,H \| --at X,Y` | Clicks a capture's element or a point. `--double`, `--right`, `--wait-change SEC`. |
| `type WINDOW TEXT [--name FIELD] [--replace] [--enter]` | Clicks the field (default role edit), types; accents intact. |
| `scroll WINDOW --down N \| --up N [--at X,Y]` | Glides over the window and turns the wheel N notches. |
| `key WINDOW KEYS [--wait-change SEC]` | `alt+left`, `ctrl+f`, `pagedown`, `enter`, `f5`, letters and digits. |
| `front WINDOW` | Brings it to the front; `"front": false` says who holds it. |
| `layout [--agent TITLE] [--frac F]` | The agent's window on the left; prints the area to its right. |
| `place WINDOW [--side right\|left\|full]` | Moves and sizes a window beside the agent's, in front. |

## Rules

- Office documents are written with office-live, not typed here.
- Click only what the user asked for. A link or button may submit, send,
  delete or buy: confirm with the user before such a click, as with any
  other tool. Never type passwords; stop at a CAPTCHA.
- The pointer is the user's: winctl moves it, and steps back while the user
  is using it. Say so before a series of clicks while the user is working.
