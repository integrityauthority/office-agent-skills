# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Fix the snippet before it runs, and show a sample when it still fails.

A model writing office_exec code repeats a handful of mistakes, and a hint
after the error costs a whole extra call each time: in one demo three of
fifteen calls went to `app, m = new_mail(...)`, a string where Office wants a
Range, and Worksheets(0). The mistakes below have only one possible meaning,
so they are corrected in the source BEFORE anything runs. Nothing runs
twice and nothing is guessed after a side effect. Every correction is
reported back in the result's "fixed" list, so the model learns the right
form instead of relying on the fix.

What is not certain stays an error, with a hint and a runnable sample
(`example`) of the right call.
"""
from __future__ import annotations

import ast
import builtins
import difflib
import importlib.util

# Helpers that return ONE object (the item), never an (app, item) pair.
SINGLE = ("new_mail", "reply", "forward", "current_mail", "add_recipients")

# Names a model guesses by analogy with new_mail. Each is new_doc(<host>).
GUESSED_NEW = {"new_excel": "excel", "new_workbook": "excel", "new_word": "word",
               "new_document": "word", "new_ppt": "ppt", "new_powerpoint": "ppt",
               "new_presentation": "ppt"}

# Office collections count from 1: Worksheets(0) can only mean the first one.
COLLECTIONS = frozenset((
    "Worksheets", "Sheets", "Workbooks", "Charts", "ChartObjects", "ListObjects",
    "Documents", "Paragraphs", "Tables", "Sections", "Rows", "Columns",
    "Presentations", "Slides", "Shapes", "Inspectors", "Explorers", "Attachments",
    "Recipients", "Folders"))

# Properties a model calls like methods. No Office object has a method of
# these names that takes no argument.
PROPERTIES = frozenset(("Count",))


def _no_save(node) -> bool:
    """doc.Close(), doc.Close(0), wb.Close(False), doc.Close(SaveChanges=0):
    a close that keeps nothing. A close that saves is left as written."""
    values = list(node.args) + [k.value for k in node.keywords]
    if len(values) > 1 or any(k.arg not in (None, "SaveChanges") for k in node.keywords):
        return False
    return not values or (isinstance(values[0], ast.Constant) and values[0].value in (0, False)
                          and not isinstance(values[0].value, str))


def _single_items(tree) -> set:
    """Names this snippet binds to an Outlook item (m = new_mail(...))."""
    names = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Assign) and isinstance(node.value, ast.Call) \
                and isinstance(node.value.func, ast.Name) and node.value.func.id in SINGLE:
            names.update(t.id for t in node.targets if isinstance(t, ast.Name))
    return names


def _assigned(tree) -> set:
    names = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Name) and isinstance(node.ctx, (ast.Store, ast.Del)):
            names.add(node.id)
        elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            names.add(node.name)
        elif isinstance(node, ast.arg):
            names.add(node.arg)
        elif isinstance(node, ast.alias):
            names.add((node.asname or node.name).split(".")[0])
        elif isinstance(node, ast.ExceptHandler) and node.name:
            names.add(node.name)
    return names


def _helpers(ns) -> list:
    return sorted(k for k, v in ns.items() if not k.startswith("_") and callable(v))


class _Fixer(ast.NodeTransformer):
    def __init__(self, ns, assigned, items=frozenset()):
        self.ns, self.assigned, self.notes = ns, assigned, []
        self.items = items
        self.helpers = _helpers(ns)

    def _known(self, name):
        return name in self.ns or name in self.assigned or hasattr(builtins, name)

    # from office_helpers import new_doc -> nothing: it is already defined.
    def visit_ImportFrom(self, node):
        names = [a.name for a in node.names]
        if node.module and node.level == 0 and names and "*" not in names \
                and all(a.asname is None and a.name in self.ns for a in node.names):
            try:
                missing = importlib.util.find_spec(node.module.split(".")[0]) is None
            except (ImportError, ValueError):
                missing = True
            if missing:
                self.notes.append(f"dropped `from {node.module} import {', '.join(names)}`: "
                                  "the helpers are already defined in office_exec")
                return None
        return node

    def visit_Assign(self, node):
        self.generic_visit(node)
        target = node.targets[0] if len(node.targets) == 1 else None
        if not (isinstance(target, (ast.Tuple, ast.List)) and len(target.elts) == 2
                and all(isinstance(e, ast.Name) for e in target.elts)):
            return node
        value = node.value
        # app, m = new_mail(...)  ->  m = new_mail(...)
        if isinstance(value, ast.Call) and isinstance(value.func, ast.Name) \
                and value.func.id in SINGLE:
            name = target.elts[1].id
            self.notes.append(f"`{target.elts[0].id}, {name} = {value.func.id}(...)` -> "
                              f"`{name} = {value.func.id}(...)`: {value.func.id} returns one "
                              "object, the item, not a pair")
            node.targets = [ast.Name(id=name, ctx=ast.Store())]
            return node
        # app, m2 = m, where m is already the single item -> m2 = m
        if isinstance(value, ast.Name) and value.id in self.ns and value.id not in self.assigned:
            current = self.ns[value.id]
            if current is not None and not isinstance(current, (tuple, list, dict, str, bytes)) \
                    and _is_office_item(current):
                name = target.elts[1].id
                self.notes.append(f"`{target.elts[0].id}, {name} = {value.id}` -> "
                                  f"`{name} = {value.id}`: {value.id} is one Outlook item, "
                                  "not an (app, item) pair")
                node.targets = [ast.Name(id=name, ctx=ast.Store())]
        return node

    def visit_Call(self, node):
        self.generic_visit(node)
        func = node.func
        if isinstance(func, ast.Name) and not self._known(func.id):
            # new_excel(...) -> new_doc('excel', ...)
            if func.id in GUESSED_NEW and "new_doc" in self.ns:
                host = GUESSED_NEW[func.id]
                self.notes.append(f"`{func.id}(...)` -> `new_doc({host!r}, ...)`: there is "
                                  f"no {func.id}; it returns the pair app, doc")
                node.func = ast.Name(id="new_doc", ctx=ast.Load())
                node.args = [ast.Constant(host)] + node.args
                return node
            # insert_contents(...) -> insert_content(...): one helper is that close.
            close = difflib.get_close_matches(func.id, self.helpers, n=2, cutoff=0.85)
            if len(close) == 1:
                self.notes.append(f"`{func.id}` -> `{close[0]}`: there is no {func.id}")
                node.func = ast.Name(id=close[0], ctx=ast.Load())
                return node
        if isinstance(func, ast.Attribute):
            # doc.Close(0) -> close_doc(doc): the same close, for a document this
            # session opened or created; the user's documents stay refused there.
            if func.attr.lower() == "close" and isinstance(func.value, ast.Name) \
                    and "close_doc" in self.ns and _no_save(node) \
                    and func.value.id not in self.items \
                    and not _is_office_item(self.ns.get(func.value.id)):
                name = func.value.id
                self.notes.append(f"`{name}.Close(...)` -> `close_doc({name})`: it closes "
                                  "a document this session opened or created, without "
                                  "saving; the user's own documents stay open")
                return ast.Call(func=ast.Name(id="close_doc", ctx=ast.Load()),
                                args=[ast.Name(id=name, ctx=ast.Load())], keywords=[])
            # wb.Worksheets(0) -> wb.Worksheets(1)
            if func.attr in COLLECTIONS and len(node.args) == 1 and not node.keywords \
                    and isinstance(node.args[0], ast.Constant) and node.args[0].value == 0 \
                    and type(node.args[0].value) is int:
                self.notes.append(f"`{func.attr}(0)` -> `{func.attr}(1)`: Office counts "
                                  "from 1, the first one is 1")
                node.args = [ast.Constant(1)]
                return node
            # doc.Paragraphs.Count() -> doc.Paragraphs.Count
            if func.attr in PROPERTIES and not node.args and not node.keywords:
                self.notes.append(f"`.{func.attr}()` -> `.{func.attr}`: it is a property, "
                                  "not a method")
                return func
        return node


def _is_office_item(value) -> bool:
    """An Outlook item (raw or behind the guard), never a pair."""
    try:
        return value.Class in (43, 53, 26, 46)    # mail, meeting request, appointment, report
    except Exception:
        return False


def autofix(code: str, ns: dict) -> tuple[str, list]:
    """(code to run, notes). The code unchanged and no notes when there is
    nothing certain to fix, or when it does not parse (the syntax error is
    then reported as it is)."""
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError:
        return code, []
    try:
        fixer = _Fixer(ns or {}, _assigned(tree), _single_items(tree))
        tree = fixer.visit(tree)
        if not fixer.notes:
            return code, []
        ast.fix_missing_locations(tree)
        return ast.unparse(tree), fixer.notes
    except Exception:                                    # a fix never breaks a call
        return code, []


# --------------------------------------------------------------- samples ---

EXAMPLES = {
    "import": "app, doc = new_doc('word')        # no import: every helper is defined",
    "pair": ("app, doc = new_doc('word')        # new_doc/open_doc/attach: a pair\n"
             "doc.Content.InsertAfter('Some text')"),
    "single": ("m = new_mail(subject='Subject', body='Some text')   # one object\n"
               "insert_content(m, table=[['A', 'B'], [1, 2]], after='Some text')"),
    "com_object": ("ws = wb.Worksheets(1)\n"
                   "chart.SetSourceData(ws.Range('A1:B5'))      # a Range, not 'A1:B5'"),
    "index": ("ws = wb.Worksheets(1)              # the first; Office counts from 1\n"
              "n = doc.Tables.Count               # check before Tables(n)"),
    "paragraphs": ("doc.Content.InsertParagraphAfter()\n"
                   "doc.Content.InsertAfter('A new paragraph')"),
    "excel_find": ("cell = ws.UsedRange.Find(What='keyword', LookIn=-4163, LookAt=2)  # keywords\n"
                   "row = cell.Row if cell is not None else None"),
    "edit": ("insert_content(doc, html='<p>A new paragraph</p>', after='a phrase of the paragraph before'\n"
             "edit_table(doc, table=1, cells={(2, 3): 1500})\n"
             "remove_content(doc, contains='part of the paragraph to remove')"),
}


def example_for(error_text: str, hint: str = "") -> str:
    """A runnable sample of the right call for an error, or ''."""
    text = f"{error_text} {hint}"
    if "ModuleNotFoundError" in text or "nothing to import" in text:
        return EXAMPLES["import"]
    if "'tuple' object" in text:
        return EXAMPLES["pair"]
    if "values to unpack" in text:
        return EXAMPLES["single"]
    if "can not be converted to a COM object" in text:
        return EXAMPLES["com_object"]
    if "-2147352565" in text or "Invalid index" in text:
        return EXAMPLES["index"]
    if "requested member of the collection does not exist" in text:
        return EXAMPLES["paragraphs"]
    if "Type mismatch" in text or "-2147352571" in text:
        return EXAMPLES["excel_find"]
    if "InsertFile" in text or "HTMLBody" in text or "insert_content" in hint:
        return EXAMPLES["edit"]
    return ""
