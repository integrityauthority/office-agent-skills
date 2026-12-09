# Outlook: meetings, formatting and pitfalls

Reference for the `office-live` skill. The basics (the helpers, the approval
rule, the readback) are in SKILL.md; this file has the rest. Every helper
here is already defined inside `office_exec`; none needs an import.

## Formatting

Pass `html=` for anything beyond plain paragraphs — bold, lists, tables,
links. Outlook's default font is applied around it, and when the item is
displayed the user's own signature is kept, with your text above it.
`body=` takes plain text; blank lines become paragraphs.

## Organising a meeting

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
  question as the time slot — in Hermes one `clarify` with buttons, your
  proposal as the first choice (e.g. "Subject: Strategy review — OK?"). Do
  not ask about what you can infer, and never ask twice. `clarify` waits a
  short while (`agent.clarify_timeout`, 90 s by default) and then answers
  `"outcome": "timed_out"`: go ahead with your proposals, compose the item,
  and say which ones you chose — the user still reviews it before sending.
  Without a question tool, compose with your proposals and say so.
- **What is checked:** everyone's free/busy as Exchange publishes it — the
  same data as the Scheduling Assistant: busy, tentative, out of office,
  working elsewhere. The user is included unless `include_me=False`. Slots
  with a tentative booking are offered only after the fully free ones.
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

## Things that will bite

- **Names are fine in `to=` — check what they resolved to.** The readback shows
  the address each name landed on. If `unresolved` is not empty, or an address
  is not the person the user meant (two Smiths), say so and ask; do not
  guess. `resolve(name)` is there when you need the address before composing.
- **Do not read Outlook properties by hand to check a draft.** The readback
  already has it; a hand-written check tends to guess names that do not exist
  (`Recipients.Account` — Recipients is a collection).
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
- **A mail editor has no tracked changes.** Never read `Revisions` or set
  `TrackRevisions` in an item's `WordEditor` — reading them can freeze
  Outlook, and the guard refuses both. Edit with `insert_content` /
  `replace_all`.
- In an Outlook draft never use `Range.InsertFile` (it is refused: it puts the
  file on the draft as an attachment) or rebuild `HTMLBody` by hand (it resets
  the editor): `insert_content` keeps the signature, the recipients and the
  attachments as they are.
