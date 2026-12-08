---
name: office-live
description: 'Work live in the user''s running Microsoft Office on Windows over COM — read and edit the OPEN Word, Excel or PowerPoint document, create a NEW one in front of the user, and in classic Outlook search and read mail, compose new mail, replies and forwards with attachments, use contacts and the calendar, and book meetings (free/busy, rooms, Teams). Use when the user refers to "this document", "the open file", "my selection", "my inbox", "reply to that email", "my calendar", or asks for a new report, letter or table in Word, Excel or PowerPoint: open it with new_doc and write it there so they watch it take shape; when asked to open Word or Excel, start it and open the document there. Outlook items are composed and shown for review — this skill never sends or saves mail. Non-ASCII text (accents, dashes) goes through office_exec only, never computer-use typing or a .vbs/.ps1 script, which corrupt it. Do NOT use to fill a template file or batch-produce files nobody watches, and do NOT use on non-Windows machines.'
license: MIT
compatibility: Windows with Microsoft Office desktop (Word, Excel, PowerPoint, classic Outlook) and Python with pywin32.
metadata:
  version: "2.8.4"
  author: Integritás Hatóság
---

# office-live

Drives Word, Excel and PowerPoint through one file, `scripts/office.py` in
this skill's directory: `${HERMES_SKILL_DIR}` in Hermes, in Claude Code the
base directory it gives when the skill loads, elsewhere the folder this
SKILL.md is in. Edit the window the user already has
open. When they ask you to open Word or Excel, start that application yourself.
Edits appear in their window immediately. Word edits land as tracked revisions
they can accept or reject.

Everything runs on the interpreter Hermes already uses — pywin32 is installed
there, so there is nothing to set up. In Claude Code, Codex and ChatGPT the
office-connector plugin starts the same kernel with the `python` on the user's
PATH, which needs pywin32 and `mcp` installed.

## Read in the background, write in front of the user

- **Reading** documents — one or many, to answer, summarise, compare or
  collect — happens at file level, in the background: the file-reader tools
  (`file_read`, `file_find`). Do not open a Word or Excel window just to read
  a file the user has not opened.
- **Producing** a document — a letter, a table, a summary the user will keep
  — happens here, in a document open in front of them: `new_doc` or
  `open_doc`, then write into it, so they watch it take shape and can
  correct it. Do not build the deliverable as a closed file in the background
  and hand over only a path.

## Text you add is marked for review

When the deployment sets `OFFICE_LIVE_MARK_AI=on` (`office_status` reports it
under `ai_marking`), every piece of text an `office_exec` call adds is marked
so the user can see what to review: a thick underline in `#0F9ED5` (or
`OFFICE_LIVE_MARK_COLOR`) in Word, PowerPoint and Outlook drafts and
meetings, and a double underline in Excel, which has no thick or coloured
underline. The rest of the formatting stays as you set it. A new document you
write from scratch is marked in full.

You do not apply it. The tool does, after each call, in every document you
reached through `attach`, `new_doc` or `open_doc`, and `new_mail`, `reply`,
`forward` and `new_appointment` mark the text they insert. The reply lists
what was marked under `marked`. Do not remove a mark and do not underline
text to imitate one: the user takes it off by removing the underline once
they have reviewed the text. Code: `scripts/ai_mark.py`.

- **Word:** the call runs with Track Changes on, so the new text can be found.
  A document that was not tracking returns to that state with your changes
  accepted (and marked), unless your call turned tracking on itself.
- **Text the tool cannot see** — typed into an open Outlook draft through its
  `WordEditor` — mark yourself with `mark_ai(range)`; it takes a Word range, a
  PowerPoint `TextRange2` or an Excel range.

## How to call it

**In Hermes, use the `office_status` and `office_exec` tools — nothing else.**
They may sit in the tool-search catalogue rather than your visible tool list;
if so, call `office_exec` anyway, or `tool_describe("office_exec")` once and
then call it. Do **not** run `office.py` through `terminal`, and do not write
your own `win32com` code in `execute_code`: both skip the warm connection, the
persistent namespace and the plugin's guard. `execute_code` also has no
`win32com` module, so that import fails. (The command line exists for agents
without the plugin — see the last section — and when it detects Hermes it
tells you to come back here.)

**In Claude Code, use the same three tools from the office-connector plugin's
`office-kernel` MCP server** — listed as
`mcp__plugin_office-connector_office-kernel__office_exec` (and `__office_status`,
`__office_reset`); this skill calls them by their short names. If they are
deferred, load them with tool search first. Do not run `office.py` through
Bash and do not write your own `win32com` code in a Python one-off instead:
both skip the warm connection, the persistent namespace and the guard. If the
tools are not there even after a tool search, the server did not start: tell
the user (`/mcp` shows why — usually a `python` without `mcp` or pywin32), and
until it is fixed use the route in the last section.

**In Codex and ChatGPT**, the office-connector plugin starts the same
`office-kernel` MCP server from its `mcp.json`: use its `office_status`,
`office_exec` and `office_reset` tools exactly as above, by whatever prefix
the app gives them, and not `office.py` through a shell. If they are missing,
tell the user that the plugin's MCP server is not running (the app's MCP
settings show why), and until it is fixed use the route in the last section.

Through Hermes' `tool_call`, `calls` is an array of objects and `arguments` an object:
`{"calls": [{"name": "office_exec", "arguments": {"code": "..."}}]}`. Do not
send either as a string with JSON in it. The extra layer of escaping is where
calls break: a stray `}` or a `\xe9` makes the whole call invalid.

**What comes back.** `{"ok": true, "result": ..., "stdout": ...}`. A failure
carries `error`, `hint` and, for the common slips, `example`: a runnable
sample of the right call. Adapt the sample; do not resend the line that
failed. Slips that have only one possible meaning are corrected before the
snippet runs, and the result's `fixed` lists each correction: write that form
next time. They are `app, m = new_mail(...)` (one object: `m = new_mail(...)`),
`new_excel()` (`new_doc('excel')`), `Worksheets(0)` (Office counts from 1),
`.Count()` (a property), a near-miss of a helper's name, and importing a
helper that is already defined. `doc = new_doc('word')` without unpacking
works too: the pair answers as the document.

## Text encoding

Accented letters and every other non-ASCII character must be an ordinary Python
string inside `office_exec`. COM receives that string as Unicode, so `á`,
`ő` and an en dash arrive in Word unchanged. Write them as they are. Do not
spell them as `\xe9` or `\u00e9`: JSON has no `\x`, and re-typing a text in
escaped form garbles words (one wrong code and `á` comes back as `é`).

Do **not** write a `.vbs`, `.js`, `.wsf` or `.ps1` and run it with `cscript`,
`wscript` or PowerShell, and do **not** type the document body with
`computer-use`. Windows Script Host reads a UTF-8 file as the system ANSI
code page (Windows-1250 on a Central European PC). The UTF-8 bytes of `á` (`C3 A1`)
become `Ăˇ`, and an en dash becomes `â€“`. A UTF-8 BOM does not fix this.
`cscript` only treats a file as Unicode when it is UTF-16 LE with a BOM, and
that route is still the wrong one: stay on `office_exec`.

`office_exec` runs the snippet against one COM connection kept warm for the
whole session, and the Python namespace **persists between calls**, so you
attach once and keep the variables:

```
office_status()                      # what is open; call this first
office_exec("app, doc = attach('word')")
office_exec("doc.TrackRevisions = True; doc.Paragraphs.Count")
office_exec("doc.Content.Text[-300:]")      # verify by reading back
office_reset()                       # only after Office was closed and reopened
```

`office_exec` returns the value of the last expression, plus anything you
`print()`. Everything in the recipes below works inside it unchanged.

**In Hermes, if `office_exec` is not in your tools** and
`tool_describe(names=["office_exec"])` does not know it either, the
office-connector plugin is missing: say so to the user and stop. Do not fall
back to `execute_code` (it has no `win32com`) or to `terminal`.

**Other agents without the plugin** (no office-connector plugin, in any
host) — this skill also ships standalone — import the
module in their own Python that has pywin32. Same functions, but the namespace
does not survive between calls, so do the whole read → modify → verify in one
snippet. `<skill dir>` is this skill's directory (`${HERMES_SKILL_DIR}` in
Hermes, the base directory Claude Code gives when the skill loads):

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

## Files you open yourself

`attach()` works on what the user already has open. To work on a file that is
closed, open it through the skill so it can be closed again afterwards:

```python
app, wb = open_doc("excel", r"C:\...\jelentes.xlsx")   # tracked as ours
...read or edit...
close_doc(wb)                     # allowed: we opened it

app, wb = new_doc("excel")        # create from scratch
save_as(wb, r"C:\...\uj.xlsx")   # allowed: we created it
close_doc(wb)
```

`close_doc` and `save_as` **refuse the user's own documents** — closing their
window or redirecting where their file saves is their call, not yours. Raw
`doc.Close(...)` and `doc.SaveAs(...)` stay blocked for everything, because a
regex cannot tell whose document it is; the refusal names the helper to use.

## Starting Word or Excel

When the user asks you to open Word or Excel, or to create or open a document
in one of them, start the application. Do not ask them to launch it.

```python
app, doc = new_doc("word", launch=True)
app, wb = open_doc("excel", r"C:\...\jelentes.xlsx", launch=True)
```

`launch=True` starts the app only when it is not already running, and shows
the window. PowerPoint is the same (`"ppt"`) when they ask for it. Do not
start Outlook this way, and do not launch an app they did not ask for. A
closed workbook that only needs reading still goes through openpyxl.

One window while the document is unsaved. A call that only runs
`new_doc("word", launch=True)` has already opened the document. The next
`office_exec` must call `new_doc` again with the same arguments: it returns
that same document, whether the previous call succeeded or raised. Do not
call `Documents.Add`, and do not pass `fresh=True` to continue the same
report. `fresh=True` is only for when the user explicitly wants an additional
document. Once the document has been saved or closed, `new_doc` may open
another. If an earlier attempt left partial text, replace the body before
writing again (`doc.Content.Delete()` in Word) so the new text is not appended
beside the old. Do not set a table style by name; `Table Grid` does not exist
in a Word in another language. Turn borders on with `table.Borders.Enable = 1`.

Word style names are localized. A Word in another language has no style
named `Title`, `Heading 1` or `Table Grid`, and assigning those names raises
"The requested member of the collection does not exist" (in the local
language) after the document already exists. Set a
style by its built-in id: `-63` title, `-75` subtitle, `-2` heading 1,
`-3` heading 2, `-1` normal. Leave a table on the default style.

```python
app, doc = new_doc("word", launch=True)

def add(text, style=-1):        # -63 title, -2 heading 1, -3 heading 2, -1 normal
    rng = doc.Content
    rng.Collapse(0)             # wdCollapseEnd: write at the end
    rng.InsertAfter(text)
    rng.Style = style
    rng.InsertParagraphAfter()

add("Title", -63)
add("Background", -2)
add("First paragraph.")
# on a later retry this same call returns the document above
```

`TypeText` belongs to `app.Selection`, not to a range: `doc.Content.TypeText`
raises AttributeError, and `doc.Selection` does not exist.

`visible=False` hides the *document*, never the application — the user's other windows stay put. `save_as` refuses an existing target (Excel would answer with a modal dialog, which over COM is a hang), except the path the document already has: after an edit, `save_as(doc, doc.FullName)` or `doc.Save()` saves it in place.

`openpyxl` is available here too, for reading or writing a closed workbook
without opening Excel at all. Prefer it when the file does not need to be
visible: it is roughly seventy times faster than COM.

**Never drive Office with hand-written `win32com.client.GetActiveObject(...)`.**
That skips the early-binding repair, the tracked-changes verification and the
AutoRecovery guard documented below — every one of which exists because the
naive version silently did the wrong thing.

`attach(host, name=None)` returns `(app, doc)` and raises `OfficeError` with an
actionable `.hint`. From there you have the whole COM object model — write COM
calls directly, there is no wrapper layer to learn.

Two more helpers come with it, and they are what make writing your own script
better than any fixed tool list:

```python
from office import attach, explore, probe

explore(doc, "footnote")      # -> {'methods': ['Footnotes'], ...}
explore(doc.Paragraphs(1))    # what a paragraph actually offers
```

**`explore(obj, contains=None)`** lists the live object's real methods and
properties. When no recipe below covers what you need, explore instead of
guessing method names — the answer comes from Word's own type library, so it
cannot be a hallucination.

```python
before = probe(doc)
...make the edit...
after = probe(doc)
print(before["sha"] != after["sha"], before["revisions"], after["revisions"])
```

**`probe(doc)`** fingerprints the document (paragraph/revision counts, a content
hash, the tail). Two probes that compare equal prove **nothing changed** — this
is how you catch a COM call that returns `True` and does nothing. Works on all
three apps.

### Editing what is already there: insert_content, remove_content, edit_table

The user asks for a change to something that exists — "put the numbers in the
mail as a table", "add a risks section before Methodology", "drop the second
point", "the 2021 figure is 3 197". Three helpers do it in every app, on a
Word document, an open Outlook draft or meeting (what `new_mail`, `reply`,
`forward` or `current_mail()` gave, or `None` for the one on screen), a
PowerPoint presentation or slide, an Excel workbook or sheet. The place is
named by a phrase of its text, never by counting paragraphs. A whole word as
written wins over part of a longer word ("Mutató" finds the table header, not
"mutatóit"), then case and accents are ignored. Each answers with the text
around the change, so no second call is needed to check it. A paragraph that
sits right before a table is handled: the new text goes between the two, not
into the first cell, and removing it leaves no empty line.

```python
m = current_mail()                                   # or the m new_mail returned
insert_content(m, table=[["Mutató", "Érték"], ["Eljárások", 25276]],
               after="összefoglaltam")               # a real table, under that paragraph
insert_content(doc, html="<h2>Kockázatok</h2><ul><li>túlárazás</li></ul>",
               before="Módszertan")                  # Word: a Heading 2 and a list
insert_content(doc, text="Záró mondat.")             # the end (in a mail: above the signature)
insert_content(pres, text="Új pont", after="Első pont")   # PowerPoint: the next bullet
insert_content(pres, table=rows, slide=2)            # a table shape on slide 2
insert_content(wb, table=rows, sheet="Összesítő")    # Excel: below the data, header bold
edit_table(doc, table="Mutató", cells={(2, 2): 25277}, add_rows=[["Év", 2021]])
edit_table(doc, table=1, cells={"B3": 9150})         # or the table's number, from 1
remove_content(m, contains="alsó becslés")           # that paragraph; what="row"|"table"
```

`text=` is plain text (paragraphs on blank lines), `html=` simple HTML
(headings, bold, italic, links, lists, `<table>`), `table=` rows with the
header first (or a list of dicts). Numbers in tables are written the
Hungarian way (`25 276`, `2,4`; a year stays `2021`) and right-aligned. In
Word with Track Changes on (or the AI mark on) the change is a tracked
revision like every other edit; in a mail it gets the AI mark when that is on.
Do not use `Paragraphs(n).Range.InsertParagraphAfter()` to add text after a
paragraph that a table follows: Word puts it into the table's first cell.

In an Outlook draft never use `Range.InsertFile` (it is refused: it puts the
file on the draft as an attachment) or rebuild `HTMLBody` by hand (it resets
the editor): `insert_content` keeps the signature, the recipients and the
attachments as they are.

### Bulk edits: one call, all containers, all three apps

`replace_all` works on Word, Excel and PowerPoint, and reaches the places a
naive loop misses:

| app | what it covers | tracking |
| --- | --- | --- |
| Word | every story: body, tables, headers, footers, footnotes, endnotes, comments, text boxes | each hit is a reviewable revision |
| Excel | every worksheet's cells, plus shape and table text | none — Excel has no revision tracking, so back up first |
| PowerPoint | every slide's shapes, tables and speaker notes | none |

In Word, `doc.Content` is the body **only**. Headers, footers, footnotes,
endnotes, comments and text boxes are separate **stories** — that is how a
find-and-replace reports success while the header still names the person you
just anonymised. Verified: 5 occurrences across body, header, footer and a
footnote all replaced in one call.

```python
from office import attach, replace_all, probe

app, doc = attach("word")
doc.TrackRevisions = True
rows = replace_all(doc, [("John Smith", "[PERSON-1]"),
                         ("1234567890", "[TAX-ID]")])
print(rows)
# [{'old': 'John Smith', 'visible_before': 67, 'visible_after': 0,
#   'replaced': 67, 'in_revisions': 67, 'inserted': 67,
#   'found': True, 'long_pattern': False, 'complete': True}, ...]
```

Read the row like this:

| field | meaning |
| --- | --- |
| `visible_before` / `visible_after` | occurrences in the text **as it will read once revisions are accepted** |
| `replaced` | how many actually changed |
| `in_revisions` | old copies still in the file, but only as tracked deletions — normal, that is the review trail |
| `inserted` | occurrences of the new text |
| `found` | whether the old text was there at all (`replaced: 0, found: False` means "nothing to do", not "failed") |
| `complete` | **never `True` while the old text is still visible** |

### Track Changes changes what "verify" means

With tracking on, a replacement does **not** remove the old text: Word keeps
those characters and marks them as a deletion revision. They are still in
`Range.Text`. Counting raw text therefore reports `before=1, after=1,
replaced=0` for an edit that plainly worked, and the document reads
`old textnew text` because the struck-out old text sits next to the new.

That is expected, not a bug. Verify against the **accepted** view instead:

```python
from office import final_text
"John Smith" in doc.Content.Text          # True — the deletion mark
"John Smith" in final_text(doc.Content)   # False — what the reader will see
```

`count_text(doc, needle, accepted=False)` counts raw characters if you ever
need the other view. `probe()` already hashes the accepted text.

### Long patterns: Find.Text stops at 255 characters

Word rejects a longer search string outright ("the string is too long").
Passing a whole paragraph as one `Find.Text` therefore fails. `replace_all`
detects this and switches to a range-based path automatically
(`long_pattern: True` in the row). If you are writing Find code yourself,
match on a **short, unique fragment** instead of the entire paragraph.

`count_text(doc, needle)` counts across whichever app the document belongs to.
`text_chunks(doc)` returns every piece of text, `doc_kind(doc)` says which app
it is, and `final_text(rng)` / `stories(doc)` are Word-specific. Measured: 200
replacements across 7 Word stories in ~2 s.

Everything else in this skill — `attach`, `probe`, `explore`, `status` — works
on all three apps. Only revision tracking and `final_text` are Word-only,
because only Word has revisions.

### Prefer one script over many calls

You are writing the script, so do the whole job in it: read, branch, loop, edit
every match, verify, and `print()` only the summary. Intermediate values never
enter your context, so a 200-row sweep costs the same as a one-liner. With
the plugin (in any host) the whole script goes into one `office_exec` call.

```python
# every heading in one pass, with proof — one tool call
app, doc = attach("word")
before = probe(doc)
doc.TrackRevisions = True
touched = []
for i, para in enumerate(doc.Paragraphs, 1):
    if para.OutlineLevel < 10 and not para.Range.Text.strip().endswith(":"):   # a heading, in any language
        para.Range.InsertAfter(":")
        touched.append(i)
after = probe(doc)
print({"touched": touched, "changed": before["sha"] != after["sha"],
       "revisions": (before["revisions"], after["revisions"])})
```

## Preflight — always first

```
office_status()                 # or, inside a snippet: status()
```

Reports for each app: running or not, which documents are open, saved state,
and for Word whether tracking is on and how many revisions exist.

- **"pywin32 is not installed"** → not native Windows Python. The COM route
  does not exist here. Say so and stop.
- **"not reachable over COM"** → the app is closed, *or* running with no
  document open (Office only registers itself once a document is loaded). If
  the user asked you to open Word or Excel, call `new_doc` or `open_doc` with
  `launch=True`. Otherwise ask which file they want.

`status` also reports `com.early_binding`:

- `true` → normal. Named COM arguments work.
- `false` → **do not edit yet.** COM fell back to dynamic dispatch, where
  `Find.Execute(Replace=2)` returns `True` and replaces nothing. `attach()`
  purges and rebuilds the makepy cache automatically on first use, so `false`
  means that failed too — usually pywin32's bitness does not match Office.
  Report it instead of writing blind; every write in this mode is unverifiable.

`status` further reports, per document, `storage` and `backup_possible`.
Neither is a permission check — they tell you what to say afterwards, not
whether to proceed:

- `local` — a file exists, so back it up first.
- `sharepoint` — no local copy to back up. Edit, and say that the site's
  version history is the only undo.
- `unsaved` — never saved, so there is nothing to copy. **Edit it anyway.**
  The live document is the one on screen; there is no other copy to protect.
  Mention afterwards that it is still unsaved.

If several documents are open, name the one you mean and confirm before
writing.

**Stop if `status` flags a document with `WARNING`.** That flag means one
specific thing: the open document is an AutoRecovery copy, not the user's
file. After a crash, sleep, or a dropped network share, Office silently
reopens files that way — the workbook becomes `name (version 1).xlsb` in a
hidden per-user folder, or the file sits in a temp folder. Editing one
succeeds, reads back correctly, and changes **nothing in the user's real
file**. Observed exactly that here. Do not edit a flagged document: tell the
user what is actually open, and let them decide whether to recover it or
reopen the original.

A never-saved document is **not** this case and carries no flag. Edit it.

## Safety protocol

1. `status` — confirm you are on the right document.
2. `backup(doc)` — saves and copies the file as
   `name.bak-<timestamp>.ext`. **Report the path.** When there is no file to
   copy — SharePoint/OneDrive, or a document that was never saved — this step
   simply does not apply. Say so and carry on; it is never a reason to refuse
   the edit or to ask the user to save first.
3. **Word: turn tracking on** (`doc.TrackRevisions = True`) before editing.
4. Edit **additively** — never touch existing revisions.
5. **Verify by reading back** (next section).
6. Report the backup path and the revision count so the user knows what to review.

Bulk or structural changes (delete sections, reformat everything, rewrite a
sheet) — do not do them in place. Say so and offer a new file instead.

## Verification — the rule that matters

**A call reporting success is not evidence that anything changed.** Two real
failures found on this exact stack:

- A widely used Excel MCP server returns `{"success": true,
  "cells_formatted": 4}` while applying nothing, because it silently drops
  keys it does not recognise.
- `Find.Execute(Replace=2)` under pywin32's *dynamic* dispatch runs the search,
  returns `True`, and **replaces nothing**. `attach()` works around this with
  early binding — but the class of bug is why the rule exists.
- `Footnotes.Add(rng, "text")` positionally puts the text in the `Type` slot,
  creates an EMPTY footnote, and leaks a truncated copy into the body. Named
  arguments work. When a COM call takes optional arguments, name them.
- With Track Changes on, replaced text is **kept as a deletion revision**, so
  raw text counts do not drop. Verify with `final_text` / `count_text(...,
  accepted=True)`, never with `Range.Text` alone.
- `Find.Text` is capped at 255 characters; longer patterns are rejected.
- **Writing a date over COM shifts it by your UTC offset.** pywin32 sends every
  datetime as UTC; Office stores what it gets as local time. Measured: an
  Outlook meeting set for 10:00 landed at 09:00, and an Excel deadline at
  midnight became **23:00 the day before**. Always write dates through
  `com_date(...)` — `ws.Range("B2").Value = com_date("2026-11-13")`. Reading
  needs nothing: drop the `tzinfo` and the value is the local wall clock.
- Assigning `Paragraphs(n).Range.Text = ...` **swallows the paragraph mark and
  merges the paragraph into the next one** — the paragraph count drifts and the
  edit is not atomic. For text substitution use `replace_all`; to change one
  paragraph's wording, replace its text through Find rather than by assigning
  to its Range.

So after every write, re-read the affected region and compare with what you
intended. Report what you observed, not what you asked for. Word's
`Paragraphs(n).Range` includes the paragraph mark, so `InsertAfter` lands at
the *start of paragraph n+1* — verify where the text actually went, not where
you expected it.

## Recipes

### Word

```python
app, doc = attach("word")
doc.TrackRevisions = True

doc.Content.Text                              # full text
[p.Range.Text for p in doc.Paragraphs][:20]   # by paragraph
[(r.Type, r.Author, r.Range.Text) for r in doc.Revisions]   # 1=insert 2=delete

f = doc.Content.Find                          # targeted replace
f.Text, f.Replacement.Text = "old", "new"
f.Execute(Replace=2)

doc.Paragraphs(12).Range.InsertParagraphAfter()      # new empty paragraph 13
r = doc.Paragraphs(13).Range
r.MoveEnd(Unit=1, Count=-1)                           # 1 = wdCharacter: keep the paragraph mark out
r.Text = "A new paragraph."                           # assigning the full Range would merge it (gotcha above)

doc.Comments.Add(doc.Paragraphs(4).Range, "This needs clarifying.")

# FOOTNOTE — always name the arguments. Positional silently corrupts:
# Footnotes.Add(rng, "Ket. 44. par.") puts the string in the Type slot and
# leaks a truncated "Ket. 44. p" into the BODY, leaving an empty footnote.
# Verified on this stack; cost an agent 20 turns before it worked around it.
doc.Footnotes.Add(Range=doc.Paragraphs(4).Range, Text="Ket. 44. par.")
doc.Tables(1).Cell(2, 3).Range.Text = "42"
```

### Excel

```python
app, wb = attach("excel", name="jelentes")
ws = wb.Worksheets("Adatok")

ws.UsedRange.Address                          # what is actually filled
ws.Range("A1:D50").Value                      # values (2D tuple)
ws.Range("A1:D50").Formula                    # formulas instead

ws.Range("B2").Value = 42                     # single cell
ws.Range("A5:C5").Value = [["Total", 3, 9]]   # a row: 2D list
ws.Range("C10").Formula = "=SUM(C2:C9)"

hdr = ws.Range("A1:D1")                       # formatting
hdr.Font.Bold = True
hdr.Interior.Color = 0xF2E1D9                 # BGR, not RGB
ws.Columns("A:D").AutoFit()
```

Excel has no revision tracking — that is exactly why the backup step is not
optional here, and why you keep the previous values before overwriting.

### PowerPoint

```python
app, pres = attach("ppt")

[(s.SlideIndex, s.Shapes.Title.TextFrame.TextRange.Text)
 for s in pres.Slides if s.Shapes.HasTitle]

s = pres.Slides(4)
s.Shapes(1).TextFrame.TextRange.Text = "New title"
s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "Speaker note."
pres.Slides.AddSlide(pres.Slides.Count + 1, pres.SlideMaster.CustomLayouts(2))
```

### Outlook

The Outlook helpers below are Python functions already defined inside
`office_exec`: write `office_exec(code="print(find_mail(since_days=7))")`.
They are not separate tools — calling `find_mail` as a tool fails — and they
need no import.

Classic Outlook only (`OUTLOOK.EXE`). The new Outlook (`olk.exe`) has no COM
interface at all — if `status()` says Outlook is not running and the user has
it open, that is why; say so instead of retrying.

**The approval rule is built in: you compose, the user sends.** Every Outlook
object you get is wrapped so that `.Send()`, `.Save()`, `.Delete()`,
`.Move()`, `.Copy()` and `.Close()` are refused, and setting `UnRead` or flags
on an existing message is refused too. Build the item, call `.Display()` (the
helpers do it for you), and tell the user it is open for them to review — they
press Send or Save. Never claim a message was sent.

```python
status()["outlook"]                    # running? accounts, unread, drafts

# search — summaries only, newest first, no bodies (they are large and private)
find_mail(since_days=7)
find_mail(query="missing documents", since_days=30)
find_mail(sender="smith", unread=True)          # name OR e-mail address
find_mail(folder_name="sent", since="2026-10-01", until="2026-10-15")
get_mail(entry_id, max_chars=4000)               # one message, with body
current_mail()                                   # what the user has selected/open: readback dict
                                                 # AND the item (c["subject"], c.Body); max_chars=
# an open item's text as Word: wd = c.GetInspector.WordEditor; wd.Content.Find,
# wd.Range(a, b), wd.Hyperlinks.Add(...) work. It has no .Selection
# (wd.Application.Selection has). Saving, closing or mailing it is refused.

# compose — opened for the user, NOT sent
new_mail(to=["john.smith@example.org"], subject="Missing documents",
         html="<p>Dear Mr Smith,</p><p>The <b>15-day</b> deadline ...</p>"
              "<ul><li>first</li><li>second</li></ul>",
         attachments=[r"C:\...\request.pdf"])
#   new_mail also takes cc= and bcc= (a name, an address, or a list)
reply(entry_id, body="Thanks, I will take a look.")      # reply-all on the thread; text ABOVE the quote
reply(entry_id, html="...", reply_all=False)             # the sender alone, only when asked
forward(entry_id, to="x@example.org", cc="Jane Doe", body="FYI.")
add_attachment(item, r"C:\...\annex.docx")
add_recipients(cc="Jane Doe")          # "put Jane on CC" AFTER the draft opened: the mail open
                                       # on screen; add_recipients(m, to=, cc=, bcc=) for one you hold.
                                       # Keeps the others, resolves, returns the readback
readback(item)                                   # what it really contains

# calendar — read freely, compose meetings for the user to send
calendar(days=7)                                 # recurring meetings expanded
new_appointment("Review meeting", "2026-11-13 10:00", minutes=45,
                location="Meeting room 2", attendees=["john.smith@example.org"])
# organising a meeting: see "Organising a meeting" below
find_meeting_times(["John Smith", "Jane Doe"], minutes=60, days=5, room=True)
free_busy(["John Smith"], start="2026-11-30", days=5)   # who is busy / away when
find_rooms(min_capacity=8, start="2026-11-30 10:00", minutes=60)
working_hours()                                  # the user's own, from Outlook

# contacts
resolve("John Smith")            # address book (GAL) -> {"name", "email"}
find_contact("Smith")            # Contacts folder + address book
new_contact("Test User", email="...", company="...")
```

Formatting: pass `html=` for anything beyond plain paragraphs — bold, lists,
tables, links. Outlook's default font is applied around it, and when the item
is displayed the user's own signature is kept, with your text above it
(verified live). `body=` takes plain text; blank lines become paragraphs.

**Verification is built in — do not write it yourself.** End the snippet with
the item and it prints its readback: every recipient with the SMTP address it
resolved to, `unresolved` names, attachments, the start of the text, and
`sent: false`. `readback(item)` returns the same as a dict. One call composes
AND proves:

```python
m = new_mail(to="Jane Doe", subject="...", html="...", attachments=[...])
m        # -> {"recipients": [{"name": "Dr Jane Doe", "email": "jane.doe@...",
         #     "resolved": true}], "unresolved": [], "attachments": [...], ...}
```

Do not read Outlook properties by hand to check a draft — an agent did, guessed
`Recipients.Account` (no such thing; Recipients is a collection) and spent a
turn on the error.

**After composing, say what happened: the draft is open in Outlook for the
user to check and send.** Never write that you sent it — the readback's
`status` says `NOT sent`. If a call fails after the window opened, the draft
may already be on screen: look before composing a second one.

**When the user answers a message you are discussing, reply on its thread,
to everyone on it** — `reply` does reply-all by default and keeps the quoted
original; `new_mail` would start a new thread and drop the others. Use
`reply_all=False` only when the user says to answer the sender alone; say
who the reply goes to. `reply` and `forward` take the
`entry_id` from `find_mail` (positionally or as `entry_id=`) or the row
itself. To find someone's mail, filter in the call —
`find_mail(sender="smith", since_days=14)` — rather than fetching everything
and filtering in Python; a summary row has `unread` (and `read`).

### Organising a meeting

"Set up a meeting with Smith and Doe next week" is three calls: find the
times, let the user pick, compose the invitation.

```python
r = find_meeting_times(["John Smith", "Jane Doe"], minutes=60,
                       start="2026-11-30", days=5, room=True)
r["unresolved"]     # names that matched nobody or several people: ASK first
r["people"]         # who was checked, with away_days (out of office)
r["slots"]          # [{"start", "end", "conflicts": [], "rooms": [...]}, ...]
r.get("note")       # e.g. no time suits everyone — the slots then name conflicts

m = new_appointment("Project kick-off", "2026-12-01 10:00", minutes=60,
                    attendees=["John Smith", "Jane Doe"], optional=["Ann Lee"],
                    room=r["slots"][0]["rooms"][0], teams=True,
                    html="<p>Agenda:</p><ul><li>scope</li><li>deadlines</li></ul>"
                         '<p>Background: <a href="https://...">the memo</a></p>')
m                   # readback: attendees, room, teams: true, description, NOT sent
```

- **Show the user the options and let them choose** — list two or three
  slots with the free room, and mention anyone `away_days` or `remote`
  (working elsewhere: they will join on Teams). Compose only after they pick.
- **Missing subject or description: ask once, briefly, then carry on.** When
  the user gave no subject or nothing to put in the description and you
  cannot take it from the conversation, propose your own and ask in the SAME
  question call as the time slot — in Hermes one `clarify` with buttons, your
  proposal as the first choice (e.g. "Subject: Strategy review — OK?"). Do
  not ask about what you can infer, and never ask twice. `clarify` waits a
  short while (`agent.clarify_timeout`, 90 s by default) and then answers
  `"outcome": "timed_out"`: go ahead with your proposals, compose the item,
  and say which ones you chose — the user still reviews it before sending.
  Without a question tool, compose with your proposals and say so.
- **What is checked:** everyone's free/busy as Exchange publishes it — the
  same data as the Scheduling Assistant: busy, tentative, out of office
  (leave, sick days, when entered in the calendar), working elsewhere. The
  user is included unless `include_me=False`. Slots with a tentative booking
  are offered only after the fully free ones.
- **Working hours:** the user's own, read from Outlook (`working_hours()`).
  Colleagues' working hours are **not** readable over COM — the window is
  the same for everyone. If the user says someone only works mornings, pass
  `hours=("08:00", "12:00")`. Free/busy reaches about four weeks ahead.
- **Rooms:** `room=True` asks for one that fits everyone (`room=12` for a
  given size). Each slot lists up to three free rooms, smallest that fits
  first. `find_rooms()` lists them all with their capacity; a room without
  a capacity on record is left out of a capacity search. The room is invited
  as a resource, so Exchange books it when the user sends — not before.
- **Teams:** `teams=True` presses the Teams add-in's own button on the open
  item (there is no object-model call for it) and waits for the join link;
  where Outlook already adds Teams to every meeting it notes that instead.
  Read `teams` in the answer: if it is `false`, tell the user to press
  *Teams meeting* in the ribbon before sending.
- **Description:** `html=` is rebuilt in the item's editor — paragraphs,
  bold/italic, bullet and numbered lists, clickable links. With `teams=True`
  the Teams block is added first and the description goes above it, so the
  add-in's rewrite of the body cannot drop your links.
- **Slow call?** A call that runs past the timeout keeps running in Office
  (the Teams button alone can take a minute). The answer says "STILL
  RUNNING": do not compose the meeting again. Call again after a short wait;
  the late result comes with that answer.
- Names that do not resolve (`unresolved`), or a person with no free/busy
  (`note`: "not checked"), are **not** in the result. Say so; never present
  a slot as suiting someone whose calendar was not read.

Things that will bite:

- **Names are fine in `to=` — check what they resolved to.** The readback shows
  the address each name landed on. If `unresolved` is not empty, or an address
  is not the person the user meant (two Smiths), say so and ask; do not
  guess. `resolve(name)` is there when you need the address before composing.
- **Outlook collections are not callable**: `item.Recipients.Item(1)`, not
  `item.Recipients(1)` (TypeError under early binding).
- **Searching by e-mail address**: for an Exchange sender the plain
  `fromemail` field holds an X500 path, not the SMTP address. `find_mail(
  sender=...)` also checks the SMTP property; hand-written DASL must too
  (`0x5D01001F`), or it finds a fraction of the mail.
- **Dates in filters**: Jet syntax (`[ReceivedTime] >= '...'`) matches local
  time exactly, but Outlook reads the date in the **Windows short-date
  order**: on a dd/MM/yyyy machine `'2026-12-01'` meant 12 January, and a
  one-day calendar search came back empty. DASL date filters read the value
  as UTC and miss messages at the edges; with a trailing `Z` they silently
  matched almost the whole inbox. The helpers handle both — write the date
  as you like in `find_mail(since=...)` / `calendar(start=...)`, and do not
  hand-write Restrict date filters.
- **Outlook's own AutoSave**: an unsent item left open is saved to Drafts by
  Outlook itself after a few minutes. That is Outlook, not you — nothing is
  sent — but mention it if the user leaves drafts lying open.
- `find_mail` returns every item kind (mail, meeting requests and responses,
  delivery reports) labelled with `kind`; filter on it rather than assuming
  everything is a message.

## Performance — and when NOT to use this skill

Measured on this stack, 200 replacements across a 60-paragraph document with a
table, header, footer and footnote:

| route | time | in place? | tracked changes? |
| --- | --- | --- | --- |
| `replace_all` over COM | ~2 s | yes, file stays open | yes |
| python-docx on a closed copy | ~0.03 s | no — must close, edit, reopen | no |

COM is ~70x slower and always will be: it is cross-process RPC into a running
GUI application. That is the wrong thing to optimise, because a single model
turn costs far more than 2 s. What actually wastes time is turns — so do the
whole job in one script, and never loop a COM call per paragraph.

**Use python-docx instead when** the job is bulk rewriting, the file is local
and closed (or can be), and nobody needs tracked revisions. **Use this skill
when** the document is open in front of the user, lives on SharePoint, or the
edits must land as reviewable revisions. `office_exec` keeps one COM
connection warm for the whole session, so the attach cost is paid once.

## Failure modes

| Symptom | Cause | What to do |
| --- | --- | --- |
| `pywin32 is not installed` | not native Windows Python | Stop; COM is unavailable here. |
| `not reachable over COM` | app closed, or open with no document | If they asked for Word or Excel, `new_doc` or `open_doc` with `launch=True`. Otherwise ask which file. |
| `no open document` | app running, nothing loaded | Ask which file to open. |
| Call returns `True` but nothing changed | dynamic-dispatch misbind | Use `attach()` (early binding). Always read back. |
| Command hangs | modal dialog open in Office | Ask the user to dismiss it. Do not retry blindly. |
| Outlook freezes while a mail is edited | the mail editor's `Revisions` were read (Track Changes does not exist in a mail) | Never read `Revisions` or set `TrackRevisions` in a mail editor; the guard refuses both. Edit with `insert_content` / `replace_all`. |
| `Office rejected the call` | app busy mid-operation | Wait, retry once, then tell the user. |
| Stale COM errors after reopening Office | the kernel holds dead refs | `office_reset()`. |
| `too many values to unpack (expected 2)` | `app, m = new_mail(...)` | Mail helpers return one object: `m = new_mail(...)`. Only `attach`/`new_doc`/`open_doc` return a pair. |
| `can not be converted to a COM object` | a string or the `(app, doc)` pair where Office wants an object | `ws.Range("A1:B5")`, not `"A1:B5"`; `doc`, not the pair. |
| `never been saved to disk` | `backup()` on an untitled document | Nothing to back up. Make the edit and say it is still unsaved. |
| A command-line answer carries `prefer` | you called `office.py` through `terminal` inside Hermes | Switch to `office_exec`; the same code runs there unchanged. |
| No `office_exec` in Claude Code, even after tool search | the plugin's `office-kernel` MCP server did not start | Tell the user; `/mcp` shows the error (often `python` without `mcp` or pywin32). Meanwhile use the command line below. |

## Boundaries

- **Never accept or reject revisions.** Not `AcceptAll()`, not `RejectAll()`,
  not `Revisions(n).Accept()`, and not "just to get a clean state first" —
  that reasoning is exactly what destroys an audit trail. Observed failure: an
  agent asked to make one edit called `AcceptAll()` first, erasing four
  revisions that were waiting for human review. Review decisions belong to the
  user; you only add.
- **Never present a file built another way as live work.** If you produced the
  result with openpyxl or python-docx instead of in the open document, say so
  plainly. Hermes recorded this lesson itself after a session that generated a
  new workbook while the user had asked for the open one — it tried to write
  it here, could not (plugin skills are read-only to the curator), and put it
  in the `xlsx` skill instead.
- Never `Close()`, `SaveAs`, or `Quit`. Saving in place after a confirmed edit
  is fine; closing and deleting are not.
- Never disable `TrackRevisions` or `DisplayAlerts` to make something succeed.

`office_exec` (and the command line) refuse these calls outright. **Importing
the module in your own Python cannot** — once you hold the COM object, Python
can call anything, so on that path these rules are enforced only by you
following them. One more reason to stay on `office_exec`.

## Without the plugin

Only for agents that do not have the `office_exec` tool — another agent, or
this skill installed standalone. Inside Hermes with the plugin, these answer
with a `prefer` note pointing back to `office_exec`; in Claude Code, Codex or
ChatGPT with the plugin, use `office_exec` as well.

Run with a Python that has pywin32 (`python -c "import win32com.client"`
succeeds): `python <skill dir>/scripts/office.py` (`${HERMES_SKILL_DIR}` in
Hermes, the base directory Claude Code gives when the skill loads), shortened to
`office.py` below. If no such Python exists, say so and stop; do not install
packages on your own.

```
office.py status                                   # all apps at once
office.py word structure | text | selection | revisions
office.py excel sheets | read --range "Adatok!A1:D50" [--formulas]
office.py excel write --range "Adatok!B2" --values "[[1,2],[3,4]]"
office.py ppt outline
office.py backup --host word
office.py exec --warm --code "app, doc = attach('word'); doc.Name"   # state persists
office.py reset                                    # after Office restarts
```

The warm daemon starts itself and exits after 45 idle minutes. Never wrap the
command in `subprocess.run` inside your own Python — import the module instead.
