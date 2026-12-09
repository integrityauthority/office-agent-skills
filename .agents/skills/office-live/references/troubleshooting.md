# Troubleshooting, verification details and performance

Reference for the `office-live` skill: what the answers of `replace_all`
mean, the COM pitfalls behind the "verify by reading back" rule, the failure
table, and when not to use COM at all.

## replace_all: what each row means

| app | what it covers | tracking |
| --- | --- | --- |
| Word | every story: body, tables, headers, footers, footnotes, endnotes, comments, text boxes | each hit is a reviewable revision |
| Excel | every worksheet's cells, plus shape and table text | none — Excel has no revision tracking, so back up first |
| PowerPoint | every slide's shapes, tables and speaker notes | none |

In Word, `doc.Content` is the body **only**. Headers, footers, footnotes,
endnotes, comments and text boxes are separate **stories** — that is how a
find-and-replace reports success while the header still names the person you
just anonymised.

```python
rows = replace_all(doc, [("John Smith", "[PERSON-1]"), ("1234567890", "[TAX-ID]")])
# [{'old': 'John Smith', 'visible_before': 67, 'visible_after': 0,
#   'replaced': 67, 'in_revisions': 67, 'inserted': 67,
#   'found': True, 'long_pattern': False, 'complete': True}, ...]
```

| field | meaning |
| --- | --- |
| `visible_before` / `visible_after` | occurrences in the text **as it will read once revisions are accepted** |
| `replaced` | how many actually changed |
| `in_revisions` | old copies still in the file, but only as tracked deletions — normal, that is the review trail |
| `inserted` | occurrences of the new text |
| `found` | whether the old text was there at all (`replaced: 0, found: False` means "nothing to do", not "failed") |
| `complete` | **never `True` while the old text is still visible** |

**Long patterns.** Word's `Find.Text` stops at 255 characters and rejects a
longer search string outright. `replace_all` detects this and switches to a
range-based path (`long_pattern: True`). In your own Find code, match on a
short, unique fragment instead of a whole paragraph.

`count_text(doc, needle)` counts in any of the three apps (`accepted=False`
counts raw characters, deletion marks included). `text_chunks(doc)` returns
every piece of text, `doc_kind(doc)` says which app it is, and
`final_text(rng)` / `stories(doc)` are Word-specific.

## Why "verify by reading back"

A call reporting success is not evidence that anything changed:

- `Find.Execute(Replace=2)` under pywin32's *dynamic* dispatch runs the search,
  returns `True`, and **replaces nothing**. `attach()` works around this with
  early binding; `status()["com"]["early_binding"]` says whether it worked.
- `Footnotes.Add(rng, "text")` positionally puts the text in the `Type` slot,
  creates an EMPTY footnote, and leaks a truncated copy into the body. Named
  arguments work. When a COM call takes optional arguments, name them.
- With Track Changes on, replaced text is **kept as a deletion revision**, so
  raw text counts do not drop and the document reads `old textnew text` in
  `Range.Text`. Verify with `final_text` / `count_text(..., accepted=True)`.
- **Writing a date over COM shifts it by your UTC offset.** pywin32 sends every
  datetime as UTC; Office stores what it gets as local time: a meeting set for
  10:00 lands at 09:00, a midnight deadline at 23:00 the day before. Always
  write dates through `com_date(...)`. Reading needs nothing: drop the
  `tzinfo` and the value is the local wall clock.
- Assigning `Paragraphs(n).Range.Text = ...` **swallows the paragraph mark and
  merges the paragraph into the next one**. Use `replace_all`, Find, or
  `insert_content` / `remove_content`.
- Word's `Paragraphs(n).Range` includes the paragraph mark, so `InsertAfter`
  lands at the *start of paragraph n+1*. `Paragraphs(n).Range.InsertParagraphAfter()`
  before a table puts the text into the table's first cell.

## Failure modes

| Symptom | Cause | What to do |
| --- | --- | --- |
| `pywin32 is not installed` | not native Windows Python | Stop; COM is unavailable here. |
| `not reachable over COM` | app closed, or open with no document | If they asked for Word or Excel, `new_doc` or `open_doc` with `launch=True`. Otherwise ask which file. |
| `no open document` | app running, nothing loaded | Ask which file to open. |
| Call returns `True` but nothing changed | dynamic-dispatch misbind | Use `attach()` (early binding). Always read back. |
| Command hangs | modal dialog open in Office | Ask the user to dismiss it. Do not retry blindly. |
| `STILL RUNNING` / outcome `UNKNOWN` | the call ran past the timeout, or the kernel stopped | Do not repeat it: read the document back first, then continue. |
| `kernel_restarted` in the answer | the kernel process had stopped and was started again | Variables from earlier calls are gone: attach again. |
| Outlook freezes while a mail is edited | the mail editor's `Revisions` were read | Never read `Revisions` or set `TrackRevisions` in a mail editor; the guard refuses both. |
| `Office rejected the call` | app busy mid-operation | Wait, retry once, then tell the user. |
| Stale COM errors after reopening Office | the kernel holds dead refs | `office_reset()`. |
| `too many values to unpack (expected 2)` | `app, m = new_mail(...)` | Mail helpers return one object: `m = new_mail(...)`. Only `attach`/`new_doc`/`open_doc` return a pair. |
| `can not be converted to a COM object` | a string or the `(app, doc)` pair where Office wants an object | `ws.Range("A1:B5")`, not `"A1:B5"`; `doc`, not the pair. |
| `never been saved to disk` | `backup()` on an untitled document | Nothing to back up. Make the edit and say it is still unsaved. |
| `refused: ...` | the guard rail | The reason names the safe route. Do not look for a way around it. |
| A command-line answer carries `prefer` | you called `office.py` through `terminal` inside Hermes | Switch to `office_exec`; the same code runs there unchanged. |
| No `office_exec` in Claude Code, even after tool search | the plugin's `office-kernel` MCP server did not start | Tell the user; `/mcp` shows the error (often `python` without `mcp` or pywin32). Meanwhile use [the command line](command-line.md). |

## Performance — and when NOT to use this skill

200 replacements across a 60-paragraph document with a table, header, footer
and footnote:

| route | time | in place? | tracked changes? |
| --- | --- | --- | --- |
| `replace_all` over COM | ~2 s | yes, file stays open | yes |
| python-docx on a closed copy | ~0.03 s | no — must close, edit, reopen | no |

COM is ~70x slower and always will be: it is cross-process RPC into a running
GUI application. What actually wastes time is turns — so do the whole job in
one script, and never loop a COM call per paragraph.

**Use python-docx or openpyxl instead when** the job is bulk rewriting, the
file is local and closed (or can be), and nobody needs tracked revisions.
**Use this skill when** the document is open in front of the user, lives on
SharePoint, or the edits must land as reviewable revisions.
