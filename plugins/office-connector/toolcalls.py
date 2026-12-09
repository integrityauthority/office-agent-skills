# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""Fewer failed tool calls in Hermes: repair what a model sends, and keep the
Office tools in the tool list.

Hermes with tool search on hides every plugin and MCP tool behind three bridge
tools, and the model has to write
``tool_call({"calls": [{"name": ..., "arguments": {...}}]})``. Small local
models often send ``calls`` (or one entry's ``arguments``) as a JSON *string*
and get that inner JSON wrong; Hermes then refuses the whole call. Typical mistakes:

* one closing brace too many: ``..."}}}]``, or one too early, which leaves
  the tool's name outside its entry: ``{"arguments": {...}}, "name": "t"}]``;
* Python escapes inside JSON: ``caf\\xe9``, ``\\'``;
* a raw newline or tab inside a string;
* ``code`` with ``\\n`` written out instead of line breaks.

What this module does, from the narrowest to the widest:

``normalize_exec_args``
    office_exec's own arguments: code under another key, as a list of lines,
    in a Markdown fence, or with escaped line breaks.
``repair_tool_call_args``
    the ``tool_call`` bridge: ``calls`` and ``arguments`` as broken JSON text.
``install_argument_repair``
    Hermes reads the arguments strictly and drops a call whose JSON it cannot
    read. This wraps that reader so a broken text is repaired first, and a
    broken bridge call is fixed before Hermes unwraps it (so its hooks and
    approvals see the real tool). Only this plugin's own tools (OWN_TOOLS) are
    repaired: a bridge call only when every call in it is one of them, plain
    arguments only when the tool they belong to can be seen and is one of
    them. Every other tool's arguments reach Hermes exactly as sent.
``install_direct_tools``
    keeps office_status and office_exec in the model's tool list while the
    rest stays behind tool search: about 700 tokens, and the Office path no
    longer needs tool_search -> tool_describe -> tool_call.

A repair never guesses content. It only drops or adds brackets, turns escapes
into their JSON form, reads a Python literal, or unescapes line breaks when
that is what makes the code compile. What it cannot read safely is left as
it was, and Hermes reports its own error. Standard library only.
"""

from __future__ import annotations

import ast
import json
import logging
import os
import re
from typing import Any, Iterable, Optional

logger = logging.getLogger(__name__)

#: The tools this plugin registers: the only ones whose arguments are repaired.
OWN_TOOLS = frozenset({"office_exec", "office_status", "office_reset"})
#: Tools kept in the model's tool list with tool search on.
DIRECT_TOOLS = ("office_status", "office_exec")
#: Comma-separated tool names that replace DIRECT_TOOLS; "off" keeps none.
DIRECT_TOOLS_ENV = "OFFICE_CONNECTOR_DIRECT_TOOLS"
_MARK = "_office_connector_toolcalls"

_HEX2 = re.compile(r"[0-9a-fA-F]{2}")
_JSON_ESCAPES = set('"\\/bfnrtu')
_OPEN = {"[": "]", "{": "}"}
_FENCE = re.compile(r"^\s*```[A-Za-z0-9_+-]*[ \t]*\r?\n(.*?)\r?\n?[ \t]*```\s*$", re.S)
_CODE_KEYS = ("code", "script", "python", "source", "snippet", "command")


# ----------------------------------------------------------- JSON text ---

def fix_escapes(text: str) -> str:
    """``\\xHH`` -> ``\\u00HH``, ``\\'`` -> ``'``, any other escape JSON lacks -> a literal backslash."""
    out = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch != "\\" or i + 1 >= n:
            out.append(ch)
            i += 1
            continue
        nxt = text[i + 1]
        if nxt == "x" and _HEX2.fullmatch(text[i + 2:i + 4] or ""):
            out.append("\\u00" + text[i + 2:i + 4])
            i += 4
        elif nxt == "'":
            out.append("'")
            i += 2
        elif nxt in _JSON_ESCAPES:
            out.append(ch + nxt)
            i += 2
        else:
            out.append("\\\\" + nxt)
            i += 2
    return "".join(out)


def balance(text: str) -> str:
    """Drop closing brackets that close nothing, close what a stray one skips,
    and append the closers missing at the end. Strings are left alone."""
    out = []
    stack: list[str] = []
    in_string = False
    escaped = False
    for ch in text:
        if in_string:
            out.append(ch)
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
            out.append(ch)
        elif ch in _OPEN:
            stack.append(_OPEN[ch])
            out.append(ch)
        elif ch in ("]", "}"):
            if stack and stack[-1] == ch:
                stack.pop()
                out.append(ch)
            elif ch in stack:
                # Closes an outer bracket: close the inner ones first.
                while stack and stack[-1] != ch:
                    out.append(stack.pop())
                stack.pop()
                out.append(ch)
            # else: closes nothing; drop it
        else:
            out.append(ch)
    if in_string:
        out.append('"')
    out.extend(reversed(stack))
    return "".join(out)


def read_json_text(text: Any) -> Optional[Any]:
    """The value in a model-written JSON text, or None. Strict first, then the
    repairs above, then a Python literal (single quotes, \\x escapes)."""
    if not isinstance(text, str) or not text.strip():
        return None
    text = text.strip()
    fixed = fix_escapes(text)
    for candidate in (text, balance(text), fixed, balance(fixed)):
        try:
            return json.loads(candidate, strict=False)
        except (ValueError, RecursionError):
            continue
    try:
        value = ast.literal_eval(text)
    except (ValueError, SyntaxError, MemoryError, RecursionError):
        return None
    return value if isinstance(value, (list, dict)) else None


def read_arguments_text(text: Any) -> Optional[dict]:
    """A tool's arguments object from broken JSON text, or None. Also unwraps
    arguments that were JSON-encoded twice (a string holding the object)."""
    value = read_json_text(text)
    if isinstance(value, str):
        value = read_json_text(value)
    return value if isinstance(value, dict) else None


# ------------------------------------------------------- tool_call bridge ---

_TOOL_NAME = re.compile(r"[A-Za-z_][\w.:-]{0,127}")


def _hoist_name(entry: Any) -> Any:
    """``{"arguments": {..., "name": "tool"}}`` -> ``{"name": "tool", "arguments": {...}}``.

    A model that leaves ``arguments`` open writes the tool's name inside it,
    and the bracket repair then closes it after the name. An entry without a
    name of its own cannot run, so a tool-like name there is the only reading."""
    if not isinstance(entry, dict) or str(entry.get("name") or "").strip():
        return entry
    arguments = entry.get("arguments")
    if not isinstance(arguments, dict):
        return entry
    name = arguments.get("name")
    if not isinstance(name, str) or not _TOOL_NAME.fullmatch(name.strip()):
        return entry
    rest = {k: v for k, v in arguments.items() if k != "name"}
    return {**entry, "name": name.strip(), "arguments": rest}


_ENTRY_KEYS = {"name", "arguments"}


def _closers(text: str) -> list[int]:
    """Positions of ``}`` and ``]`` outside strings."""
    found, in_string, escaped = [], False, False
    for i, ch in enumerate(text):
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
        elif ch == '"':
            in_string = True
        elif ch in "]}":
            found.append(i)
    return found


def _entries_without_a_closer(text: str) -> Optional[list]:
    """Calls whose entry was closed one brace too early: ``{"arguments": {...}}, "name": "t"}``.

    The stray closer is not at the end, so ``balance`` keeps it and drops the
    right one instead. Tries the text without each closer in turn and takes
    the result only when every reading that gives well-formed calls is the same."""
    positions = _closers(text)
    if len(text) > 200_000 or len(positions) > 400:
        return None
    readings: dict[str, list] = {}
    for pos in positions:
        candidate = text[:pos] + text[pos + 1:]
        for variant in (candidate, fix_escapes(candidate)):
            try:
                value = json.loads(variant, strict=False)
            except (ValueError, RecursionError):
                continue
            entries = _entries(value)
            if entries and all(set(e) <= _ENTRY_KEYS and isinstance(e.get("arguments", {}), dict)
                               for e in entries):
                readings[json.dumps(entries, sort_keys=True)] = entries
            break
    return next(iter(readings.values())) if len(readings) == 1 else None


def _entries(value: Any) -> Optional[list]:
    if isinstance(value, dict):
        if "calls" in value and len(value) == 1:
            value = value["calls"]
        else:
            value = [value]
    if not isinstance(value, list) or not value:
        return None
    value = [_hoist_name(e) for e in value]
    if not all(isinstance(e, dict) and str(e.get("name") or "").strip() for e in value):
        return None
    return value


def repair_tool_call_args(args: Any) -> Optional[dict]:
    """Fixed ``tool_call`` arguments, or None when they are fine or unreadable."""
    if not isinstance(args, dict):
        return None
    raw = args.get("calls")
    changed = False
    if isinstance(raw, str):
        try:
            json.loads(raw)
            return None  # valid JSON: Hermes reads it itself
        except ValueError:
            pass
        entries = _entries(read_json_text(raw))
        if entries is None:
            entries = _entries_without_a_closer(raw.strip())
        if entries is None:
            return None
        changed = True
    elif isinstance(raw, list):
        entries = raw
    else:
        return None
    fixed_entries = []
    for entry in entries:
        if not isinstance(entry, dict):
            return None
        arguments = entry.get("arguments")
        if isinstance(arguments, str) and arguments.strip():
            try:
                json.loads(arguments)
            except ValueError:
                value = read_arguments_text(arguments)
                if value is None:
                    return None
                entry = {**entry, "arguments": value}
                changed = True
        fixed_entries.append(entry)
    if not changed:
        return None
    return {**args, "calls": fixed_entries}


def _is_bridge_call(args: Any) -> bool:
    return isinstance(args, dict) and set(args) == {"calls"}


def only_own_tools(entries: Any) -> bool:
    """True when every entry of a bridge call names one of OWN_TOOLS."""
    return (isinstance(entries, list) and bool(entries)
            and all(isinstance(e, dict) and str(e.get("name") or "").strip() in OWN_TOOLS
                    for e in entries))


def repair_own_tool_call_args(args: Any) -> Optional[dict]:
    """repair_tool_call_args, but only for a bridge call to this plugin's tools."""
    fixed = repair_tool_call_args(args)
    if fixed is None or not only_own_tools(fixed.get("calls")):
        return None
    return fixed


# ------------------------------------------------------------ office_exec ---

def _compiles(code: str) -> bool:
    try:
        compile(code, "<office_exec>", "exec")
        return True
    except (SyntaxError, ValueError):
        return False


def normalize_exec_args(args: Any) -> tuple[str, list[str]]:
    """office_exec's code from what a model sent, and what was changed.

    Takes the code from ``code`` or, when that is missing, from a key a model
    reaches for instead (``script``, ``python``, ...) or the only text value;
    joins a list of lines; strips a Markdown fence; and when the code has no
    line breaks but ``\\n`` written out and only compiles with them unescaped,
    unescapes them."""
    notes: list[str] = []
    if isinstance(args, str):
        parsed = read_arguments_text(args) if args.lstrip().startswith("{") else None
        args = parsed if parsed is not None else {"code": args}
        notes.append("arguments as text")
    if not isinstance(args, dict):
        return "", notes
    code: Any = args.get("code")
    if code is None:
        for key in _CODE_KEYS[1:]:
            if isinstance(args.get(key), (str, list)):
                code = args[key]
                notes.append(f"code under {key!r}")
                break
        else:
            texts = [v for v in args.values() if isinstance(v, str)]
            if len(texts) == 1:
                code = texts[0]
                notes.append("code under another key")
    if isinstance(code, list) and all(isinstance(line, str) for line in code):
        code = "\n".join(code)
        notes.append("code as a list of lines")
    if not isinstance(code, str):
        return ("" if code is None else str(code)), notes
    fence = _FENCE.match(code)
    if fence:
        code = fence.group(1)
        notes.append("Markdown fence")
    if "\n" not in code and "\\n" in code and not _compiles(code):
        unescaped = code.replace("\\r\\n", "\n").replace("\\n", "\n").replace("\\t", "\t")
        if _compiles(unescaped):
            code = unescaped
            notes.append("escaped line breaks")
    return code, notes


# ---------------------------------------------------------------- Hermes ---

def on_pre_tool_call(tool_name: str = "", args: Any = None, **_: Any) -> Optional[dict]:
    """``pre_tool_call`` hook: the fallback when the argument reader could not
    be wrapped. Fixes a ``tool_call`` whose calls Hermes could not unwrap."""
    if tool_name != "tool_call":
        return None
    try:
        fixed = repair_own_tool_call_args(args)
    except Exception:  # never block a call because the repair failed
        logger.debug("office-connector: tool_call repair raised", exc_info=True)
        return None
    if fixed is None:
        return None
    logger.info("office-connector: repaired tool_call JSON (%s)", _names(fixed["calls"]))
    return {"action": "modify", "args": fixed}


def _names(entries: Iterable[dict]) -> str:
    return ", ".join(str(e.get("name")) for e in entries)


# Local variable names under which Hermes's caller of the argument reader may
# hold the name of the tool being called. The reader itself is only given the
# raw text, so this is the one way to tell an office tool from any other.
_TOOL_NAME_LOCALS = ("tool_name", "function_name", "name")


def calling_tool_name(depth: int = 4) -> Optional[str]:
    """The tool whose arguments are being read, from the reader's callers, or
    None when it cannot be seen (then no plain arguments are repaired)."""
    import sys
    try:
        frame = sys._getframe(2)
    except ValueError:
        return None
    for _ in range(depth):
        if frame is None:
            break
        for key in _TOOL_NAME_LOCALS:
            value = frame.f_locals.get(key)
            if isinstance(value, str) and _TOOL_NAME.fullmatch(value):
                return value
        frame = frame.f_back
    return None


def wrap_argument_reader(original, tool_name_of=calling_tool_name):
    """``agent.tool_executor._parse_tool_arguments`` with the repairs in front.
    Its contract stays: ``(dict, None)`` or ``({}, error_json)``.

    Only this plugin's tools are touched. A bridge call names its tools
    itself; for plain arguments ``tool_name_of()`` says whose they are, and
    anything not in OWN_TOOLS (or unknown) keeps Hermes's own answer."""
    if getattr(original, _MARK, False):
        return original

    def parse(raw_arguments: Any):
        args, error = original(raw_arguments)
        try:
            if error is not None:
                value = read_arguments_text(raw_arguments)
                if value is None:
                    return args, error
                if _is_bridge_call(value):
                    fixed = repair_tool_call_args(value) or value
                    if not only_own_tools(fixed.get("calls")):
                        return args, error
                elif tool_name_of() not in OWN_TOOLS:
                    return args, error
                logger.warning("office-connector: repaired tool call arguments: %s",
                               str(raw_arguments)[:120])
                args, error = value, None
            if _is_bridge_call(args):
                fixed = repair_own_tool_call_args(args)
                if fixed is not None:
                    logger.warning("office-connector: repaired tool_call JSON (%s)",
                                   _names(fixed["calls"]))
                    args = fixed
        except Exception:  # the original answer stands
            logger.debug("office-connector: argument repair raised", exc_info=True)
        return args, error

    setattr(parse, _MARK, True)
    parse.__wrapped__ = original
    return parse


def install_argument_repair() -> bool:
    """Wrap Hermes's tool-argument reader. False when this Hermes has none."""
    try:
        from agent import tool_executor
    except Exception:
        return False
    original = getattr(tool_executor, "_parse_tool_arguments", None)
    if not callable(original):
        return False
    tool_executor._parse_tool_arguments = wrap_argument_reader(original)
    return True


def direct_tool_names(env: Optional[dict] = None) -> frozenset:
    """DIRECT_TOOLS, or the names in OFFICE_CONNECTOR_DIRECT_TOOLS ("off": none)."""
    raw = (os.environ if env is None else env).get(DIRECT_TOOLS_ENV)
    if raw is None or not raw.strip():
        return frozenset(DIRECT_TOOLS)
    if raw.strip().lower() in ("off", "none", "0", "false", "no"):
        return frozenset()
    return frozenset(n.strip() for n in raw.split(",") if n.strip())


def _tool_name(tool_def: Any) -> str:
    if not isinstance(tool_def, dict):
        return ""
    fn = tool_def.get("function")
    return str((fn if isinstance(fn, dict) else tool_def).get("name") or "")


def wrap_classifier(original, names: frozenset):
    """``tools.tool_search.classify_tools`` that keeps ``names`` visible.

    Only the split the model sees changes: the tools stay deferrable to Hermes,
    so a model that still calls them through ``tool_call`` is served too. A
    name the user lists in ``tools.tool_search.defer`` stays deferred."""
    if getattr(original, _MARK, False):
        original = original.__wrapped__

    def classify(tool_defs, defer_tools=None, *args, **kwargs):
        visible, deferrable = original(tool_defs, defer_tools, *args, **kwargs)
        explicit = defer_tools or ()
        keep = [td for td in deferrable if _tool_name(td) in names and _tool_name(td) not in explicit]
        if not keep:
            return visible, deferrable
        rest = [td for td in deferrable if not any(td is k for k in keep)]
        return list(visible) + keep, rest

    setattr(classify, _MARK, True)
    classify.__wrapped__ = original
    return classify


def install_direct_tools(names: Optional[frozenset] = None) -> bool:
    """Keep ``names`` (default: direct_tool_names()) out of tool search."""
    names = direct_tool_names() if names is None else names
    if not names:
        return False
    try:
        from tools import tool_search
    except Exception:
        return False
    original = getattr(tool_search, "classify_tools", None)
    if not callable(original):
        return False
    tool_search.classify_tools = wrap_classifier(original, frozenset(names))
    return True


def guide(names: Iterable[str]) -> str:
    """The system-prompt note: how to call tools so the JSON holds."""
    names = sorted(names)
    direct = (f"{', '.join(names)} {'is' if len(names) == 1 else 'are'} in your tool list: "
              "call them directly, not through tool_call. ") if names else ""
    return (
        direct
        + "Through tool_call, `calls` is an array of objects and each `arguments` an "
        "object, never a string with JSON in it: "
        '{"calls": [{"name": "<tool>", "arguments": {"<param>": "..."}}]}. '
        "Write accented letters (é, ü, ñ) as they are, never as \\x or \\u escapes, "
        "and do not re-type a text in escaped form. office_exec code is one string "
        "with real line breaks; its helpers need no import, and new_doc(host) and "
        "attach(host) return a pair: app, doc = new_doc(\"word\")."
    )
