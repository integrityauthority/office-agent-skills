# Without the plugin: the module and the command line

Reference for the `office-live` skill. Only for agents that do not have the
`office_exec` tool — another agent, or this skill installed standalone.
Inside Hermes with the plugin, the command line answers with a `prefer` note
pointing back to `office_exec`; in Claude Code, Codex or ChatGPT with the
plugin, use `office_exec` as well.

`<skill dir>` is this skill's directory (`${HERMES_SKILL_DIR}` in Hermes, the
base directory Claude Code gives when the skill loads, elsewhere the folder
SKILL.md is in). Use a Python that has pywin32 (`python -c "import
win32com.client"` succeeds). If no such Python exists, say so and stop; do not
install packages on your own.

## Importing the module

Same functions as in `office_exec`, but the namespace does not survive between
calls, so do the whole read → modify → verify in one snippet:

```python
import sys
sys.path.insert(0, r"<skill dir>/scripts")
from office import attach, OfficeError

app, doc = attach("word")          # "word" | "excel" | "ppt"
                                   # attach("excel", name="report") picks by name
doc.TrackRevisions = True
f = doc.Content.Find
f.Text, f.Replacement.Text = "old text", "new text"
f.Execute(Replace=2)               # 2 = wdReplaceAll
print(doc.Content.Text[-300:])     # verify in the SAME call
```

On this path **no guard runs at all**: once your own Python holds the COM
object it can call anything, so the rules in SKILL.md ("Guard rails") are
kept only by you following them. One more reason to use `office_exec`.

## The command line

`python <skill dir>/scripts/office.py`, shortened to `office.py` below:

```
office.py status                                   # all apps at once
office.py word structure | text | selection | revisions
office.py excel sheets | read --range "Data!A1:D50" [--formulas]
office.py excel write --range "Data!B2" --values "[[1,2],[3,4]]"
office.py ppt outline
office.py backup --host word
office.py exec --warm --code "app, doc = attach('word'); doc.Name"   # state persists
office.py reset                                    # after Office restarts
```

`exec` and the warm daemon apply the same guard rail as `office_exec`.
`exec --warm` talks to a background daemon (127.0.0.1, a random port and a
per-user token in `%LOCALAPPDATA%\office-live\daemon.json`) that starts
itself and exits after 45 idle minutes. A call is sent once: when no answer
comes back within the timeout, the answer says the outcome is UNKNOWN — read
the document back before doing anything again, never resend.

Never wrap the command in `subprocess.run` inside your own Python — import the
module instead.
