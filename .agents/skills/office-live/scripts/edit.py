# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Edit what is already there, in every Office app, with three functions.

    insert_content(target, text=None, html=None, table=None,
                   after=None, before=None, where=None, slide=None, sheet=None)
    remove_content(target, contains, what="paragraph", every=False)
    edit_table(target, table=1, cells=None, add_rows=None, delete_rows=None)

`target` is what the agent is working on: a Word document, an Outlook draft
or meeting being composed (what new_mail, reply, forward or current_mail
returned, or None for the one open on screen), a PowerPoint presentation or
slide, an Excel workbook or sheet. The (app, doc) pair new_doc and attach
return is accepted too.

The place is named by its text, so nobody counts paragraphs: `after="Tisztelt"`
is after the paragraph containing that phrase (case and accents ignored),
`before=` before it, `where="start"|"end"` the beginning or the end. In a
mail "end" is above the signature and the quoted message.

The content is plain text (paragraphs on blank lines), simple HTML (headings,
bold, italic, links, lists, tables) or a table given as rows, the first row
the header. A table becomes a real table: Word and Outlook tables with
borders and a bold header row, a PowerPoint table shape, Excel cells.

Every call answers with what is now there around the change, so the result
needs no second look. The AI mark (ai_mark) is put on what was inserted: in
Word, PowerPoint and Excel by office_exec's own tracking, in an Outlook item
here.

Why this exists: a model asked to "put the numbers in the mail as a table"
spent 25 calls reading the plugin's source, tripped over the guard
(`Inspectors(1)`, `GetInspector()`), and tried Range.InsertFile, which put a
stray attachment on the draft instead of the table.
"""
from __future__ import annotations

import re
import unicodedata
from html.parser import HTMLParser

import ai_mark
import office
from office import OfficeError, doc_kind, final_text

WD_STYLE_NORMAL = -1
WD_AUTOFIT_CONTENT = 1
WD_SEPARATE_BY_TABS = 1
XL_PART, XL_VALUES = 2, -4163
MAIL_CLASSES = (43, 26, 53)                  # mail, appointment, meeting request
_END_BOOKMARKS = ("_MailAutoSig", "_MailOriginal")   # signature, quoted original


# ------------------------------------------------------------- the target ---

def fold(text) -> str:
    """Case- and accent-insensitive form, whitespace collapsed."""
    text = unicodedata.normalize("NFKD", str(text or ""))
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).casefold().split())


class Target:
    """What an edit acts on: kind 'word' | 'mail' | 'ppt' | 'excel', the
    document (for a mail: its editor, a Word document), and for Excel and
    PowerPoint the sheet or slide named by the caller."""

    def __init__(self, kind, doc, item=None, sheet=None, slide=None):
        self.kind, self.doc, self.item, self.sheet, self.slide = kind, doc, item, sheet, slide


def _raw(obj):
    import outlook
    return outlook._unwrap(obj)


def resolve(target, sheet=None, slide=None) -> Target:
    import outlook
    if target is None:
        target = outlook.current_mail()
        if target is None:
            raise OfficeError("nothing to edit: no document given and no mail open in Outlook",
                              "pass the document: insert_content(doc, ...), where doc is what "
                              "new_doc, open_doc or attach gave (app, doc = attach('word'))")
    if isinstance(target, tuple) and len(target) == 2:
        target = target[1]                                 # the (app, doc) pair
    raw = _raw(target)
    try:
        klass = raw.Class
    except Exception:
        klass = None
    if klass in MAIL_CLASSES:
        editor = None
        try:
            editor = raw.GetInspector.WordEditor
        except Exception:
            pass
        if editor is None:
            raise OfficeError("this Outlook item has no open editor",
                              "show it first (it is open after new_mail/reply/forward, "
                              "or open_item(entry_id) for a saved draft)")
        return Target("mail", editor, item=raw)
    kind = doc_kind(raw)
    if kind != "unknown":
        return Target(kind, raw, sheet=sheet, slide=slide)
    # A worksheet or a slide given directly.
    if hasattr(raw, "Cells") and hasattr(raw, "UsedRange"):
        return Target("excel", raw.Parent, sheet=raw)
    if hasattr(raw, "SlideIndex"):
        return Target("ppt", raw.Parent, slide=raw.SlideIndex)
    raise OfficeError(f"cannot edit {type(raw).__name__}",
                      "pass a Word document, an Outlook draft (new_mail/current_mail), "
                      "a PowerPoint presentation or slide, or an Excel workbook or sheet")


# ------------------------------------------------------------ the content ---

class _TableParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows, self.row, self.cell, self.header = [], None, None, False

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("td", "th"):
            self.cell = []
            if tag == "th" and not self.rows:
                self.header = True
        elif tag == "br" and self.cell is not None:
            self.cell.append("\n")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None and self.row is not None:
            self.row.append(" ".join("".join(self.cell).split(" ")).strip())
            self.cell = None
        elif tag == "tr" and self.row is not None:
            if self.row:
                self.rows.append(self.row)
            self.row = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(re.sub(r"\s+", " ", data))


def html_table(fragment: str) -> list[list[str]]:
    parser = _TableParser()
    parser.feed(fragment)
    parser.close()
    return parser.rows


def rows_of(table) -> list[list]:
    """A table as rows: a list of lists (the first row the header), a list of
    dicts (their keys the header), or HTML with a <table>."""
    if isinstance(table, str):
        return html_table(table)
    rows = list(table or [])
    if rows and isinstance(rows[0], dict):
        keys = list(rows[0])
        return [keys] + [[r.get(k, "") for k in keys] for r in rows]
    return [list(r) if isinstance(r, (list, tuple)) else [r] for r in rows]


def segments(text=None, html=None, table=None) -> list[tuple]:
    """The content in order: ("blocks", blocks) for paragraphs, ("table", rows)."""
    import outlook
    parts = []
    if text is not None:
        html_text = outlook._text_to_html(text)
        parts.append(html_text)
    if html is not None:
        parts.append(html)
    out = []
    for part in parts:
        pos = 0
        for m in re.finditer(r"<table\b.*?</table\s*>", part, re.I | re.S):
            blocks = outlook._html_blocks(part[pos:m.start()])
            if blocks:
                out.append(("blocks", blocks))
            rows = html_table(m.group(0))
            if rows:
                out.append(("table", rows))
            pos = m.end()
        blocks = outlook._html_blocks(part[pos:])
        if blocks:
            out.append(("blocks", blocks))
    if table is not None:
        rows = rows_of(table)
        if rows:
            out.append(("table", rows))
    if not out:
        raise OfficeError("nothing to insert", "give text=, html= or table=[[header...], [row...]]")
    return out


_SEPARATORS = None


def _separators():
    """(decimal, thousands) of the user's Windows number format, so a table
    reads the way the user writes numbers: 12 345,67 in Hungarian, 12,345.67
    in English. A space-like thousands separator becomes a no-break space, so
    a number never wraps inside a cell. Outside Windows: '.' and ','."""
    global _SEPARATORS
    if _SEPARATORS is None:
        decimal, thousands = ".", ","
        try:
            import ctypes
            get = ctypes.windll.kernel32.GetLocaleInfoEx
            buffer = ctypes.create_unicode_buffer(8)
            if get(None, 0x0E, buffer, 8):          # LOCALE_SDECIMAL
                decimal = buffer.value or decimal
            if get(None, 0x0F, buffer, 8):          # LOCALE_STHOUSAND
                thousands = buffer.value
        except Exception:
            pass
        if thousands in (" ", "\u202f"):
            thousands = "\u00a0"
        _SEPARATORS = (decimal, thousands)
    return _SEPARATORS


def _cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    decimal, thousands = _separators()
    if isinstance(value, int) and not isinstance(value, bool):
        if 1900 <= value <= 2100:                      # a year: 2021, not 2 021
            return str(value)
        return f"{value:,}".replace(",", thousands)
    if isinstance(value, float):
        whole, _, frac = f"{value:,.10g}".partition(".")
        whole = whole.replace(",", thousands)
        return whole + (decimal + frac if frac else "")
    return str(value).replace("\t", " ").replace("\r", " ").replace("\n", " ")


_NUMBER = re.compile(r"^[-+−]?[\d  .,]+(%| ?Ft| ?db| ?HUF| ?EUR| ?€)?$")


def _numeric(text: str) -> bool:
    return bool(text) and bool(_NUMBER.match(text.strip())) and any(c.isdigit() for c in text)


# ------------------------------------------------------------ Word / mail ---

def _in_table(rng) -> bool:
    """Whether rng is inside a table. Not Range.Information(wdWithInTable):
    that asks the layout, and in Outlook's mail editor a layout query can
    spin the whole of Outlook."""
    try:
        return rng.Tables.Count > 0
    except Exception:
        return False


def _word_find(doc, needle, start=0):
    """The range of the first match of needle at or after start, or None.
    Word's own Find: the phrase as written and as a whole word first, so
    "Total" finds the table header, not "totals" in the sentence above;
    then case ignored, then part of a word; last an accent-insensitive scan."""
    if not needle:
        return None
    needle = str(needle)[:200]
    single = not any(c.isspace() for c in needle)   # Word ignores whole-word for phrases
    tries = ((True, True), (False, True), (True, False), (False, False)) if single \
        else ((True, False), (False, False))
    for match_case, whole in tries:
        rng = doc.Range(start, doc.Content.End)
        find = rng.Find
        find.ClearFormatting()
        try:
            if find.Execute(needle, match_case, whole, False, False, False, True, 0):
                return rng
        except Exception:
            pass
    want = fold(needle)
    paragraphs = doc.Paragraphs
    for i in range(1, min(paragraphs.Count, 4000) + 1):
        p = paragraphs(i).Range
        if p.End > start and want in fold(p.Text):
            return p
    return None


def _anchor_word(t: Target, after, before, where):
    """(position, how it was found): always the start of a paragraph."""
    doc = t.doc
    needle = after if after is not None else before
    if needle is not None:
        rng = _word_find(doc, needle)
        if rng is None:
            raise OfficeError(f"no paragraph contains {needle!r}",
                              "read the text first (doc.Content.Text, or m.Body for a mail) "
                              "and give a phrase that is there")
        if _in_table(rng):
            span = rng.Tables(1).Range
        else:
            span = rng.Paragraphs(1).Range
        return (span.End if after is not None else span.Start,
                f"{'after' if after is not None else 'before'} {needle!r}")
    if where in (None, "end"):
        if t.kind == "mail":
            stops = []
            for name in _END_BOOKMARKS:
                try:
                    if doc.Bookmarks.Exists(name):
                        stops.append(doc.Bookmarks.Item(name).Range.Start)
                except Exception:
                    pass
            if stops:
                stop = doc.Range(min(stops), min(stops))
                # A signature laid out as a table starts at its table.
                pos = stop.Tables(1).Range.Start if _in_table(stop) else stop.Paragraphs(1).Range.Start
                # Above the empty lines that keep the signature apart, but not
                # into a table above them: its cell marks read as empty too.
                while pos > 0:
                    mark = doc.Range(pos - 1, pos)
                    prev = mark.Paragraphs(1).Range
                    # A table's end-of-row mark (\r\x07) is not an empty line,
                    # and Range.Tables does not always count it as the table.
                    if "\x07" in (mark.Text or "") + (prev.Text or "") or _in_table(mark) \
                            or prev.Text.strip("\r\x07 \v"):
                        break
                    pos = prev.Start
                return pos, "end of the text, above the signature"
        last = doc.Paragraphs(doc.Paragraphs.Count).Range
        if last.Text.strip("\r\x07 "):
            doc.Range(last.End - 1, last.End - 1).InsertAfter("\r")
            last = doc.Paragraphs(doc.Paragraphs.Count).Range
        return last.Start, "end"
    if where == "start":
        return 0, "start"
    raise OfficeError(f"unknown place {where!r}", "after='phrase', before='phrase', where='start' or 'end'")


def _word_table(doc, at, rows, header=True, mark=False, mail=False):
    """A real table at position at (the start of a paragraph). Returns its end.
    In a mail no layout calls (AutoFit, repeated header row): Outlook's
    editor can hang on them, and a mail has no pages to repeat a header on."""
    ncols = max(len(r) for r in rows)
    lines = ["\t".join(_cell(c) for c in list(r) + [""] * (ncols - len(r))) for r in rows]
    text = "\r".join(lines) + "\r"
    doc.Range(at, at).InsertBefore(text)
    rng = doc.Range(at, at + len(text))
    rng.Style = WD_STYLE_NORMAL
    rng.ListFormat.RemoveNumbers()
    table = rng.ConvertToTable(WD_SEPARATE_BY_TABS, len(rows), ncols)
    table.Borders.Enable = True
    table.Range.ParagraphFormat.SpaceAfter = 0
    table.Range.ParagraphFormat.SpaceBefore = 0
    if header:
        table.Rows(1).Range.Font.Bold = True
        if not mail:
            table.Rows(1).HeadingFormat = True
    body = [list(r) + [""] * (ncols - len(r)) for r in rows[1 if header else 0:]]
    if len(body) <= 80:
        for c in range(ncols):
            column = [_cell(r[c]) for r in body if _cell(r[c])]
            if column and all(_numeric(v) for v in column):
                for r in range(2 if header else 1, len(rows) + 1):
                    table.Cell(r, c + 1).Range.ParagraphFormat.Alignment = 2   # right
    if not mail:
        table.AutoFitBehavior(WD_AUTOFIT_CONTENT)
    if mark:
        ai_mark.mark_outlook(table.Range)
    return table.Range.End


def _around(doc, start, end, chars=260, mail=False) -> str:
    a, b = max(0, start - chars), min(doc.Content.End, end + chars)
    # As it reads once revisions are accepted; a mail editor's Revisions are
    # never read (enumerating them hung Outlook).
    text = final_text(doc.Range(a, b), revisions=not mail)
    text = text.replace("\r\x07", " |").replace("\x07", " |").replace("\r", "\n").replace("\v", "\n")
    return ("…" if a else "") + text.strip() + ("…" if b < doc.Content.End else "")


def _insert_word(t: Target, parts, after, before, where):
    import outlook
    doc = t.doc
    at, how = _anchor_word(t, after, before, where)
    # A place right before a table is the table's first cell to Word: text
    # inserted there went into cell A1. Make an empty paragraph above the
    # table and write into that.
    spacer = _table_starts_at(doc, at)
    if spacer:
        at = _paragraph_before_table(doc, at)
    start, pos = at, at
    mark = t.kind == "mail" and ai_mark.enabled()       # Word marks its own revisions
    counts = {"paragraphs": 0, "tables": 0}
    for kind, value in parts:
        if kind == "blocks":
            pos = outlook._blocks_to_word(doc, value, at=pos, mark=mark, styles=True)
            counts["paragraphs"] += len(value)
        else:
            pos = _word_table(doc, pos, value, mark=mark, mail=t.kind == "mail")
            counts["tables"] += 1
    # The empty paragraph made above a table goes again, unless the last thing
    # written is a table: two tables with nothing between them become one.
    if spacer and parts and parts[-1][0] != "table":
        rest = doc.Range(pos, pos + 1)
        if rest.Text == "\r":
            rest.Delete()
    return {"ok": True, "host": t.kind, "where": how, "inserted": counts,
            "now": _around(doc, start, pos, mail=t.kind == "mail")}


def _table_starts_at(doc, at) -> bool:
    """Whether a table begins exactly at position at. Not just "in a table":
    the place right after a table also counts as in it."""
    rng = doc.Range(at, at)
    if not _in_table(rng):
        return False
    try:
        return rng.Tables(1).Range.Start == at
    except Exception:
        return False


def _paragraph_before_table(doc, at):
    """An empty paragraph just above the table that starts at at; its start."""
    if at > 0:
        doc.Range(at - 1, at - 1).InsertAfter("\r")     # splits the paragraph above
        return at
    # A table at the very top: Split refuses row 1, so add an empty first row
    # and turn just that row into text, which leaves a paragraph above.
    table = doc.Range(0, 0).Tables(1)
    table.Rows.Add(table.Rows(1))
    row = table.Rows(1).ConvertToText(1)                # wdSeparateByTabs
    row.Text = ""
    if doc.Range(0, 1).Text != "\r":
        doc.Range(0, 0).InsertBefore("\r")
    return 0


def _remove_word(t: Target, contains, what, every):
    doc, removed, start, texts = t.doc, 0, 0, []
    for _ in range(200):
        rng = _word_find(doc, contains, start)
        if rng is None:
            break
        in_table = _in_table(rng)
        if what == "table":
            if not in_table:
                start = rng.End
                continue
            span = rng.Tables(1).Range
        elif what == "row":
            if not in_table:
                start = rng.End
                continue
            span = rng.Rows(1).Range
        else:
            span = rng.Paragraphs(1).Range
            if in_table:
                cell = rng.Cells(1).Range
                if cell.Paragraphs.Count == 1:
                    span = cell                                     # the cell's only text
                elif span.End >= cell.End:
                    # The cell's last paragraph: its end-of-cell mark stays,
                    # so the paragraph mark before it goes instead.
                    span = doc.Range(span.Start - 1, span.End - 1)
            elif span.Start > 0 and _table_starts_at(doc, span.End):
                # Right before a table Word keeps the paragraph mark: take the
                # one before it, or an empty line stays above the table.
                span = doc.Range(span.Start - 1, span.End - 1)
        texts.append(" ".join((span.Text or "").replace("\x07", " ").split())[:120])
        begin = span.Start
        if what == "table":
            rng.Tables(1).Delete()
        elif what == "row":
            rng.Rows(1).Delete()
        elif in_table and span.End >= rng.Cells(1).Range.End:
            span.Text = ""
        else:
            span.Delete()
        removed += 1
        # With Track Changes the removed text stays, as a revision: go past it.
        tracked = t.kind != "mail" and doc.TrackRevisions       # a mail is never tracked
        start = min(span.End if tracked else begin, doc.Content.End)
        if not every:
            break
    if not removed:
        raise OfficeError(f"nothing contains {contains!r}" + (f" in a {what}" if what != "paragraph" else ""),
                          "read the text first and give a phrase that is there")
    return {"ok": True, "host": t.kind, "removed": removed, "what": what, "texts": texts,
            "now": _around(doc, max(0, start - 1), start, mail=t.kind == "mail")}


def _word_tables(doc, which):
    count = doc.Tables.Count
    if isinstance(which, int):
        if not 1 <= which <= count:
            raise OfficeError(f"there is no table {which}: the document has {count}",
                              "tables count from 1 in reading order")
        return doc.Tables(which)
    want = fold(which)
    for i in range(1, count + 1):
        table = doc.Tables(i)
        if want and want in fold(table.Range.Text or ""):
            return table
    raise OfficeError(f"no table contains {which!r}",
                      f"the document has {count} table(s): give a word from a cell, "
                      "or the number, table=1 for the first")


def _table_rows(get_text, nrows, ncols, limit=15):
    rows = []
    for r in range(1, min(nrows, limit) + 1):
        rows.append([get_text(r, c) for c in range(1, ncols + 1)])
    return rows


def _word_cell_text(table, r, c, mail=False):
    try:
        return final_text(table.Cell(r, c).Range, revisions=not mail).replace("\r\x07", "").replace("\x07", "").strip()
    except Exception:
        return ""                                          # a merged cell


# -------------------------------------------------------------- PowerPoint ---

def _ppt_text(shape):
    try:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            return shape.TextFrame.TextRange
    except Exception:
        pass
    return None


def _ppt_find(pres, needle, slide=None):
    """(slide, shape, paragraph index) of the first paragraph containing needle."""
    want = fold(needle)
    slides = [pres.Slides(slide)] if slide else list(pres.Slides)
    for s in slides:
        for shape in s.Shapes:
            tr = _ppt_text(shape)
            if tr is None:
                continue
            for i in range(1, tr.Paragraphs().Count + 1):
                if want in fold(tr.Paragraphs(i).Text):
                    return s, shape, i
    return None


def _ppt_body(s):
    """The slide's main text shape: the largest one that is not the title."""
    best, area = None, 0
    for shape in s.Shapes:
        try:
            if shape.Type == 14 and shape.PlaceholderFormat.Type in (1, 3):   # title, centre title
                continue
        except Exception:
            pass
        if shape.HasTextFrame and shape.Width * shape.Height > area:
            best, area = shape, shape.Width * shape.Height
    return best


def _ppt_paragraphs(tr, index, blocks, after=True):
    """Insert the blocks as paragraphs next to paragraph index of TextRange tr."""
    texts = ["".join(r[0] for r in b["runs"]) for b in blocks]
    text = "\r".join(texts)
    if index is None:                                     # the end of the shape
        if tr.Text:
            inserted = tr.InsertAfter("\r" + text)
            offset = 1
        else:
            tr.Text = text
            inserted, offset = tr, 0
    else:
        para = tr.Paragraphs(index)
        if after:
            if para.Text.endswith("\r"):
                inserted = tr.Characters(para.Start + para.Length - 1, 0).InsertAfter("\r" + text)
                offset = 1
            else:
                inserted = para.InsertAfter("\r" + text)
                offset = 1
        else:
            inserted = para.InsertBefore(text + "\r")
            offset = 0
    pos = offset
    for b in blocks:
        for t, fmt, _ in b["runs"]:
            if "b" in fmt and t:
                inserted.Characters(pos + 1, len(t)).Font.Bold = True
            if "i" in fmt and t:
                inserted.Characters(pos + 1, len(t)).Font.Italic = True
            pos += len(t)
        pos += 1
    return len(blocks)


def _ppt_table(s, rows, below=None):
    pres = s.Parent
    width_slide, height_slide = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
    ncols = max(len(r) for r in rows)
    row_h = 24
    height = row_h * len(rows)
    left, width = width_slide * 0.06, width_slide * 0.88
    top = (below.Top + below.Height + 12) if below is not None else height_slide * 0.25
    top = max(10, min(top, height_slide - height - 10))
    shape = s.Shapes.AddTable(len(rows), ncols, left, top, width, height)
    table = shape.Table
    for r, row in enumerate(rows, 1):
        for c in range(1, ncols + 1):
            value = _cell(row[c - 1]) if c - 1 < len(row) else ""
            tr = table.Cell(r, c).Shape.TextFrame.TextRange
            tr.Text = value
            tr.Font.Size = 14 if len(rows) <= 8 else 11
            if r > 1 and _numeric(value):
                tr.ParagraphFormat.Alignment = 3                       # right
    return shape


def _insert_ppt(t: Target, parts, after, before, where):
    pres = t.doc
    needle = after if after is not None else before
    if needle is not None:
        hit = _ppt_find(pres, needle, t.slide)
        if hit is None:
            raise OfficeError(f"no slide text contains {needle!r}",
                              "read the slides' text first and give a phrase that is there")
        s, shape, index = hit
        how = f"{'after' if after is not None else 'before'} {needle!r} on slide {s.SlideIndex}"
    else:
        if not t.slide:
            raise OfficeError("which slide?", "give slide=N, or after='a phrase on the slide'")
        if not 1 <= t.slide <= pres.Slides.Count:
            raise OfficeError(f"there is no slide {t.slide}: the presentation has {pres.Slides.Count}",
                              "slides count from 1")
        s = pres.Slides(t.slide)
        shape, index = _ppt_body(s), None
        how = f"{where or 'end'} of slide {s.SlideIndex}"
    counts, below = {"paragraphs": 0, "tables": 0}, shape
    for kind, value in parts:
        if kind == "blocks":
            if shape is None:
                shape = s.Shapes.AddTextbox(1, pres.PageSetup.SlideWidth * 0.06, pres.PageSetup.SlideHeight * 0.25,
                                            pres.PageSetup.SlideWidth * 0.88, 40)
            tr = shape.TextFrame.TextRange
            if index is None and where == "start":
                index, after_flag = 1, False
            else:
                after_flag = before is None
            n = _ppt_paragraphs(tr, index, value, after=after_flag)
            if index is not None and after_flag:
                index += n
            counts["paragraphs"] += n
            below = shape
        else:
            below = _ppt_table(s, value, below)
            counts["tables"] += 1
    texts = []
    for sh in s.Shapes:
        tr = _ppt_text(sh)
        if tr is not None:
            texts.append(tr.Text.replace("\r", "\n")[:300])
        elif sh.HasTable:
            texts.append(f"[table {sh.Table.Rows.Count}×{sh.Table.Columns.Count}]")
    return {"ok": True, "host": "ppt", "where": how, "inserted": counts,
            "now": f"slide {s.SlideIndex}: " + " / ".join(texts)}


def _ppt_tables(pres, which, slide=None):
    tables = []
    slides = [pres.Slides(slide)] if slide else list(pres.Slides)
    for s in slides:
        for shape in s.Shapes:
            if shape.HasTable:
                tables.append(shape.Table)
    if isinstance(which, int):
        if not 1 <= which <= len(tables):
            raise OfficeError(f"there is no table {which}: found {len(tables)}", "tables count from 1")
        return tables[which - 1]
    want = fold(which)
    for table in tables:
        for r in range(1, table.Rows.Count + 1):
            for c in range(1, table.Columns.Count + 1):
                if want in fold(table.Cell(r, c).Shape.TextFrame.TextRange.Text):
                    return table
    raise OfficeError(f"no table contains {which!r}", f"found {len(tables)} table(s)")


# ------------------------------------------------------------------- Excel ---

def _sheet(t: Target):
    wb = t.doc
    if t.sheet is None:
        return wb.ActiveSheet
    if hasattr(t.sheet, "Cells"):
        return t.sheet
    try:
        return wb.Worksheets(t.sheet)
    except Exception:
        names = [ws.Name for ws in wb.Worksheets]
        raise OfficeError(f"no sheet {t.sheet!r}", f"the sheets are {names} (by name, or counting from 1)")


def _insert_excel(t: Target, parts, after, before, where):
    ws = _sheet(t)
    grid, headers = [], []
    for kind, value in parts:
        if kind == "blocks":
            grid += [["".join(r[0] for r in b["runs"]).replace("\v", " ")] for b in value]
        else:
            if grid:
                grid.append([])
            headers.append((len(grid), len(value[0])))
            grid += [list(r) for r in value]
    ncols = max(len(r) for r in grid) or 1
    grid = [list(r) + [""] * (ncols - len(r)) for r in grid]
    # A cell text that is a formula reaching the network (=WEBSERVICE(...), a
    # DDE link) would run as soon as Excel has it, and such text can come from
    # a mail or a document. Refused before anything is inserted.
    for r in grid:
        for v in r:
            if office.network_formula(v):
                raise OfficeError(f"refused: {v[:60]!r} is a formula that reaches the "
                                  "network or another program",
                                  "write it as text, or ask the user to enter it themselves")
    needle = after if after is not None else before
    used = ws.UsedRange
    if needle is not None:
        cell = used.Find(What=str(needle), LookIn=XL_VALUES, LookAt=XL_PART)
        if cell is None:
            raise OfficeError(f"no cell on {ws.Name} contains {needle!r}",
                              "give a phrase from a cell, or sheet='name'")
        row = cell.Row + (1 if after is not None else 0)
        col = cell.Column
        ws.Range(ws.Rows(row), ws.Rows(row + len(grid) - 1)).Insert()   # shift down: nothing is overwritten
        how = f"{'below' if after is not None else 'above'} {cell.Address.replace('$', '')}"
    elif where == "start":
        row, col = 1, used.Column
        ws.Range(ws.Rows(1), ws.Rows(len(grid))).Insert()
        how = "top of the sheet"
    else:
        empty = ws.Application.WorksheetFunction.CountA(used) == 0
        row = 1 if empty else used.Row + used.Rows.Count + 1
        col = used.Column if not empty else 1
        how = "below the data"
    target = ws.Range(ws.Cells(row, col), ws.Cells(row + len(grid) - 1, col + ncols - 1))
    target.Value = tuple(tuple("" if v is None else v for v in r) for r in grid)
    for first, width in headers:
        ws.Range(ws.Cells(row + first, col), ws.Cells(row + first, col + width - 1)).Font.Bold = True
    target.Columns.AutoFit()
    return {"ok": True, "host": "excel", "where": f"{ws.Name}: {how}",
            "written": target.Address.replace("$", ""), "rows": len(grid), "columns": ncols}


# ---------------------------------------------------------------- the API ---

def insert_content(target=None, text=None, html=None, table=None, after=None, before=None,
                   where=None, slide=None, sheet=None) -> dict:
    """Insert into what is already there. See the module docstring.

        insert_content(m, table=[["Measure", "Value"], ["Cases", 25276]],
                       after="I have summarised")          # an open mail
        insert_content(doc, html="<h2>Risks</h2><ul><li>…</li></ul>",
                       before="Methodology")                # Word
        insert_content(pres, text="New point", after="Key figures")   # PowerPoint
        insert_content(wb, table=rows, sheet="Summary")     # Excel, below the data
    """
    t = resolve(target, sheet=sheet, slide=slide)
    parts = segments(text, html, table)
    if t.kind in ("word", "mail"):
        return _insert_word(t, parts, after, before, where)
    if t.kind == "ppt":
        return _insert_ppt(t, parts, after, before, where)
    return _insert_excel(t, parts, after, before, where)


def remove_content(target=None, contains=None, what="paragraph", every=False, slide=None, sheet=None) -> dict:
    """Remove the paragraph (Word, mail, a slide's text) or row (Excel) that
    contains the phrase; what="table" the whole table around it, what="row"
    its table row. The first match only, unless every=True. In Word with
    Track Changes on, the removal is a revision the user can reject."""
    if not contains:
        raise OfficeError("what should go?", "remove_content(doc, contains='a phrase of it')")
    if what not in ("paragraph", "table", "row"):
        raise OfficeError(f"unknown what={what!r}", "paragraph, table or row")
    t = resolve(target, sheet=sheet, slide=slide)
    if t.kind in ("word", "mail"):
        return _remove_word(t, contains, what, every)
    if t.kind == "excel":
        ws = _sheet(t)
        removed = 0
        for _ in range(500):
            cell = ws.UsedRange.Find(What=str(contains), LookIn=XL_VALUES, LookAt=XL_PART)
            if cell is None:
                break
            cell.EntireRow.Delete()
            removed += 1
            if not every:
                break
        if not removed:
            raise OfficeError(f"no cell on {ws.Name} contains {contains!r}", "give a phrase from a cell")
        return {"ok": True, "host": "excel", "removed": removed, "what": "row"}
    removed, texts = 0, []
    for _ in range(200):
        hit = _ppt_find(t.doc, contains, t.slide)
        if hit is None:
            break
        s, shape, index = hit
        para = shape.TextFrame.TextRange.Paragraphs(index)
        texts.append(para.Text.strip()[:120])
        para.Delete()
        removed += 1
        if not every:
            break
    if not removed:
        raise OfficeError(f"no slide text contains {contains!r}", "read the slides first")
    return {"ok": True, "host": "ppt", "removed": removed, "what": "paragraph", "texts": texts}


def _cell_items(cells):
    """{(r, c): v}, {"r,c": v}, {"B3": v} or [(r, c, v)] -> [(r, c, v)], 1-based."""
    if not cells:
        return []
    items = cells.items() if isinstance(cells, dict) else [((x[0], x[1]), x[2]) for x in cells]
    out = []
    for key, value in items:
        if isinstance(key, str):
            m = re.fullmatch(r"\s*(\d+)\s*[,;]\s*(\d+)\s*", key)
            if m:
                key = (int(m.group(1)), int(m.group(2)))
            else:
                m = re.fullmatch(r"\s*([A-Za-z]+)(\d+)\s*", key)
                if not m:
                    raise OfficeError(f"cannot read the cell {key!r}", "use (row, column), '2,3' or 'B3'")
                col = 0
                for ch in m.group(1).upper():
                    col = col * 26 + ord(ch) - 64
                key = (int(m.group(2)), col)
        out.append((int(key[0]), int(key[1]), value))
    return out


def edit_table(target=None, table=1, cells=None, add_rows=None, delete_rows=None, slide=None) -> dict:
    """Change a table in Word, an Outlook draft or PowerPoint: table= its
    number (from 1) or a phrase in it; cells={(row, col): value} (or "B3"),
    add_rows=[[...], ...] at the end, delete_rows=[row, ...]. Answers with
    the table as it is now (first 15 rows). In Excel write the cells:
    ws.Range("B3").Value = ..."""
    t = resolve(target, slide=slide)
    if t.kind == "excel":
        raise OfficeError("an Excel table is cells", "ws.Range('B3').Value = ..., or insert_content(wb, table=...)")
    if t.kind in ("word", "mail"):
        tbl = _word_tables(t.doc, table)
        mail = t.kind == "mail"
        text = lambda r, c: _word_cell_text(tbl, r, c, mail)      # noqa: E731

        def put(r, c, v):
            tbl.Cell(r, c).Range.Text = _cell(v)
    else:
        tbl = _ppt_tables(t.doc, table, t.slide)
        text = lambda r, c: tbl.Cell(r, c).Shape.TextFrame.TextRange.Text.strip()   # noqa: E731

        def put(r, c, v):
            tbl.Cell(r, c).Shape.TextFrame.TextRange.Text = _cell(v)
    changed = 0
    for r, c, v in _cell_items(cells):
        if not (1 <= r <= tbl.Rows.Count and 1 <= c <= tbl.Columns.Count):
            raise OfficeError(f"no cell ({r}, {c}): the table is {tbl.Rows.Count}×{tbl.Columns.Count}",
                              "rows and columns count from 1, the header is row 1")
        put(r, c, v)
        changed += 1
    for row in add_rows or ():
        tbl.Rows.Add()
        n = tbl.Rows.Count
        for c, v in enumerate(list(row)[:tbl.Columns.Count], 1):
            put(n, c, v)
        if t.kind in ("word", "mail"):
            tbl.Rows(n).Range.Font.Bold = False
        changed += 1
    for r in sorted(set(delete_rows or ()), reverse=True):
        if not 1 <= r <= tbl.Rows.Count:
            raise OfficeError(f"no row {r}: the table has {tbl.Rows.Count}", "rows count from 1")
        tbl.Rows(r).Delete()
        changed += 1
    if t.kind == "mail" and ai_mark.enabled() and changed:
        ai_mark.mark_outlook(tbl.Range)
    return {"ok": True, "host": t.kind, "changed": changed,
            "size": [tbl.Rows.Count, tbl.Columns.Count],
            "rows": _table_rows(text, tbl.Rows.Count, tbl.Columns.Count)}


HELPERS = ("insert_content", "remove_content", "edit_table")
