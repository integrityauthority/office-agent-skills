# SPDX-FileCopyrightText: 2026 Integritás Hatóság (Integrity Authority, Hungary) and contributors
# SPDX-License-Identifier: MIT
"""office-connector toolcalls.py: repairs of what small models send, and the
wrappers around Hermes's argument reader and tool-search split. The broken
calls have the shape of real ones seen from a local model."""
import importlib.util
import json
import sys
import types
from pathlib import Path

import pytest

PLUGIN = Path(__file__).resolve().parent.parent / "plugins" / "office-connector"
_spec = importlib.util.spec_from_file_location("toolcalls_under_test", PLUGIN / "toolcalls.py")
tc = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(tc)

CODE = ("st = status()\\nprint(st.get('outlook'))\\ntry:\\n    print(resolve('Jane Doe'))\\n"
        "except Exception as e:\\n    print('resolve error:', e)")
# One closing brace too many.
STRAY_BRACE = '[{"name": "office_exec", "arguments": {"code": "' + CODE + '"}}}]'
# Python \x escapes in JSON, which has none.
PY_ESCAPES = ('[{"arguments": {"code": "html = (\'<p>Dear Jane,</p>\'\\n'
              '        \'<p>Caf\\xe9 cr\\xe8me \\u2014 d\\xe9j\\xe0 vu.</p>\')\\n'
              'm = new_mail(to=\'jane@example.org\', subject=\'Morning\', html=html)\\nm"},'
              ' "name": "office_exec"}]')
# `arguments` left open, so the tool's name lands inside it (the most common
# failure in a long Office session: seven times out of seven).
NAME_INSIDE = ('[{"arguments": {"code": "item = new_mail(to=\'jane@example.org\',\\n'
               '    subject=\'Szabálytalanságok – riport\', html=body, attachments=(docx, xlsx))\\n'
               'print({\'count\': len(item.Attachments)})", "name": "office_exec"}]')


# --------------------------------------------------------- typical failures ---

@pytest.mark.parametrize("text", [STRAY_BRACE, PY_ESCAPES, NAME_INSIDE])
def test_broken_calls_are_repaired(text):
    with pytest.raises(ValueError):
        json.loads(text)
    fixed = tc.repair_tool_call_args({"calls": text})
    (entry,) = fixed["calls"]
    assert entry["name"] == "office_exec"
    compile(entry["arguments"]["code"], "<office_exec>", "exec")


def test_python_escapes_become_the_letters():
    code = tc.repair_tool_call_args({"calls": PY_ESCAPES})["calls"][0]["arguments"]["code"]
    assert "Café crème" in code and "déjà vu" in code and "\u2014" in code
    assert "\\x" not in code


def test_stray_brace_keeps_the_code_intact():
    code = tc.repair_tool_call_args({"calls": STRAY_BRACE})["calls"][0]["arguments"]["code"]
    assert code.startswith("st = status()\n") and code.endswith("print('resolve error:', e)")


def test_entry_closed_too_early_gets_its_name_back():
    # A real failure: the SQL entry closed with "}}", so "name" fell outside it.
    sql = "SELECT (SELECT\\n COUNT(*) AS db FROM t FOR JSON PATH, WITHOUT_ARRAY_WRAPPER) AS adat"
    text = ('[{"arguments": {"format": "csv", "sql": "' + sql + '"}}, '
            '"name": "mcp__mssql__execute_sql"}]')
    with pytest.raises(ValueError):
        json.loads(text)
    (entry,) = tc.repair_tool_call_args({"calls": text})["calls"]
    assert entry == {"name": "mcp__mssql__execute_sql",
                     "arguments": {"format": "csv", "sql": sql.replace("\\n", "\n")}}


def test_early_closer_without_a_name_or_with_extra_keys_is_left_alone():
    assert tc.repair_tool_call_args({"calls": '[{"arguments": {"a": 1}}, "c": 2}]'}) is None
    # The only parse puts an unknown key into the entry: not a call, no guess.
    assert tc._entries_without_a_closer('[{"name": "x", "arguments": {"a": 1}}, "c": 2}]') is None


# ------------------------------------------------------------ the bridge ---

def test_valid_input_is_left_to_hermes():
    assert tc.repair_tool_call_args({"calls": [{"name": "x", "arguments": {"a": 1}}]}) is None
    assert tc.repair_tool_call_args({"calls": '[{"name": "x", "arguments": {"a": 1}}]'}) is None
    assert tc.repair_tool_call_args({"name": "x", "arguments": {"a": 1}}) is None
    assert tc.repair_tool_call_args("not a dict") is None


def test_missing_closers_are_added():
    fixed = tc.repair_tool_call_args({"calls": '[{"name": "x", "arguments": {"code": "a"}'})
    assert fixed == {"calls": [{"name": "x", "arguments": {"code": "a"}}]}


def test_raw_newline_but_not_trailing_garbage():
    assert tc.repair_tool_call_args({"calls": '[{"name": "x", "arguments": {"code": "a\nb"}}]x'}) is None
    fixed = tc.repair_tool_call_args({"calls": '[{"name": "x", "arguments": {"code": "a = 1\nb = 2"}}'})
    assert fixed["calls"][0]["arguments"]["code"] == "a = 1\nb = 2"


def test_python_literal_and_single_object():
    text = "[{'name': 'x', 'arguments': {'code': 'print(\"\\xe1\")'}}]"
    assert tc.repair_tool_call_args({"calls": text})["calls"][0]["arguments"]["code"] == 'print("á")'
    fixed = tc.repair_tool_call_args({"calls": '{"name": "x", "arguments": {"a": 1}}}'})
    assert fixed == {"calls": [{"name": "x", "arguments": {"a": 1}}]}


def test_broken_or_double_encoded_arguments_in_a_real_list():
    fixed = tc.repair_tool_call_args({"calls": [{"name": "x", "arguments": '{"code": "re.sub(\\d, 1)"'}]})
    assert fixed["calls"][0]["arguments"] == {"code": "re.sub(\\d, 1)"}
    twice = json.dumps(json.dumps({"query": "budget"}))[:-1]  # a string holding JSON, cut short
    fixed = tc.repair_tool_call_args({"calls": [{"name": "x", "arguments": twice}]})
    assert fixed["calls"][0]["arguments"] == {"query": "budget"}


def test_name_inside_arguments_is_hoisted():
    (entry,) = tc.repair_tool_call_args({"calls": NAME_INSIDE})["calls"]
    assert set(entry["arguments"]) == {"code"}
    assert "Szabálytalanságok – riport" in entry["arguments"]["code"]
    # a call that already has a name keeps its own `name` parameter
    fixed = tc.repair_tool_call_args({"calls": '[{"name": "x", "arguments": {"name": "Jane"}}}]'})
    assert fixed["calls"] == [{"name": "x", "arguments": {"name": "Jane"}}]
    # a name that is no tool name is not taken
    assert tc.repair_tool_call_args({"calls": '[{"arguments": {"name": "Jane Doe"}'}) is None


def test_unreadable_is_left_alone():
    assert tc.repair_tool_call_args({"calls": "office_exec(code=print(1))"}) is None
    assert tc.repair_tool_call_args({"calls": '[{"arguments": {"a": 1}'}) is None  # no name
    assert tc.balance('{"a": "}]{["}}') == '{"a": "}]{["}'


# ------------------------------------------------------------ office_exec ---

@pytest.mark.parametrize("args,code,note", [
    ({"code": "x = 1"}, "x = 1", None),
    ({"script": "x = 1"}, "x = 1", "code under 'script'"),
    ({"snippet_text": "x = 1"}, "x = 1", "code under another key"),
    ({"code": ["x = 1", "print(x)"]}, "x = 1\nprint(x)", "code as a list of lines"),
    ({"code": "```python\nx = 1\n```"}, "x = 1", "Markdown fence"),
    ({"code": "x = 1\\nprint(x)"}, "x = 1\nprint(x)", "escaped line breaks"),
    ('{"code": "x = 1"', "x = 1", "arguments as text"),
    ("x = 1", "x = 1", "arguments as text"),
])
def test_exec_arguments(args, code, note):
    got, notes = tc.normalize_exec_args(args)
    assert got == code
    assert (note in notes) if note else notes == []


def test_exec_escaped_newline_inside_a_string_is_kept():
    code = 'print("a\\nb")'           # a real \n escape inside a Python string
    assert tc.normalize_exec_args({"code": code}) == (code, [])


def test_exec_broken_code_that_unescaping_does_not_fix_is_kept():
    code = "print(\\n"
    assert tc.normalize_exec_args({"code": code}) == (code, [])


# ------------------------------------------------------------------ hooks ---

def test_hook_only_touches_tool_call():
    broken = {"calls": STRAY_BRACE}
    assert tc.on_pre_tool_call(tool_name="office_exec", args=broken) is None
    result = tc.on_pre_tool_call(tool_name="tool_call", args=broken)
    assert result["action"] == "modify" and result["args"]["calls"][0]["name"] == "office_exec"
    assert tc.on_pre_tool_call(tool_name="tool_call", args={"calls": []}) is None


def _strict(raw):
    """Hermes's own reader: strict JSON object or an error."""
    try:
        value = json.loads(raw)
    except (ValueError, TypeError):
        value = None
    if isinstance(value, dict):
        return value, None
    return {}, json.dumps({"error": "Invalid tool arguments"})


def test_argument_reader_repairs_and_keeps_its_contract():
    parse = tc.wrap_argument_reader(_strict, tool_name_of=lambda: "office_exec")
    assert parse('{"code": "x"}') == ({"code": "x"}, None)
    assert parse('{"code": "x"}}') == ({"code": "x"}, None)
    assert parse('{"query": "caf\\xe9"}') == ({"query": "café"}, None)
    assert parse("not json at all") == _strict("not json at all")
    args, error = parse(json.dumps({"calls": STRAY_BRACE}))
    assert error is None and args["calls"][0]["arguments"]["code"].startswith("st = status()")
    assert tc.wrap_argument_reader(parse) is parse          # wrapping twice is a no-op


@pytest.mark.parametrize("tool", ["execute_code", "terminal", "web_search", None])
def test_argument_reader_leaves_other_tools_arguments_alone(tool):
    # The reader serves every tool in Hermes; only this plugin's are repaired.
    parse = tc.wrap_argument_reader(_strict, tool_name_of=lambda: tool)
    for raw in ('{"code": "x"}}', '{"query": "caf\xe9"}', "{'code': 'x'}"):
        assert parse(raw) == _strict(raw)


def test_a_bridge_call_is_repaired_only_when_every_call_is_ours():
    parse = tc.wrap_argument_reader(_strict, tool_name_of=lambda: None)
    ours = json.dumps({"calls": STRAY_BRACE})
    args, error = parse(ours)
    assert error is None and args["calls"][0]["name"] == "office_exec"
    other = STRAY_BRACE.replace("office_exec", "terminal")
    assert parse(json.dumps({"calls": other})) == (json.loads(json.dumps({"calls": other})), None)
    assert tc.on_pre_tool_call(tool_name="tool_call", args={"calls": other}) is None
    broken_other = '{"calls": [{"name": "terminal", "arguments": {"command": "x"}}}]}'
    assert parse(broken_other) == _strict(broken_other)


def test_the_tool_name_is_found_in_the_callers_frame():
    parse = tc.wrap_argument_reader(_strict)

    def hermes_dispatch(tool_name, raw):
        return parse(raw)

    assert hermes_dispatch("office_exec", '{"code": "x"}}') == ({"code": "x"}, None)
    assert hermes_dispatch("execute_code", '{"code": "x"}}') == _strict('{"code": "x"}}')


def test_argument_reader_leaves_other_tools_calls_param_alone():
    parse = tc.wrap_argument_reader(_strict)
    raw = json.dumps({"calls": STRAY_BRACE, "mode": "x"})
    assert parse(raw) == (json.loads(raw), None)


def _defs(*names):
    return [{"type": "function", "function": {"name": n, "parameters": {}}} for n in names]


def _split(tool_defs, defer_tools=None):
    """Hermes's split: plugin tools defer, the rest stay."""
    return ([td for td in tool_defs if not td["function"]["name"].startswith(("office_", "m365_"))],
            [td for td in tool_defs if td["function"]["name"].startswith(("office_", "m365_"))])


def test_direct_tools_stay_visible():
    classify = tc.wrap_classifier(_split, frozenset(tc.DIRECT_TOOLS))
    visible, deferred = classify(_defs("terminal", "office_status", "office_exec", "office_reset", "m365_get"))
    assert [d["function"]["name"] for d in visible] == ["terminal", "office_status", "office_exec"]
    assert [d["function"]["name"] for d in deferred] == ["office_reset", "m365_get"]
    # A tool the user named in tools.tool_search.defer stays deferred.
    visible, _ = classify(_defs("office_exec"), frozenset({"office_exec"}))
    assert visible == []
    # Re-wrapping with other names replaces the list instead of stacking.
    again = tc.wrap_classifier(classify, frozenset({"m365_get"}))
    visible, _ = again(_defs("office_exec", "m365_get"))
    assert [d["function"]["name"] for d in visible] == ["m365_get"]


@pytest.mark.parametrize("raw,names", [
    (None, set(tc.DIRECT_TOOLS)), ("", set(tc.DIRECT_TOOLS)), ("off", set()),
    ("office_exec, m365_search", {"office_exec", "m365_search"}),
])
def test_direct_tool_names_from_env(raw, names):
    env = {} if raw is None else {tc.DIRECT_TOOLS_ENV: raw}
    assert tc.direct_tool_names(env) == names


def test_install_wraps_hermes_modules(monkeypatch):
    executor = types.ModuleType("agent.tool_executor")
    executor._parse_tool_arguments = _strict
    search = types.ModuleType("tools.tool_search")
    search.classify_tools = _split
    monkeypatch.setitem(sys.modules, "agent", types.ModuleType("agent"))
    monkeypatch.setitem(sys.modules, "agent.tool_executor", executor)
    monkeypatch.setitem(sys.modules, "tools", types.ModuleType("tools"))
    monkeypatch.setitem(sys.modules, "tools.tool_search", search)
    sys.modules["agent"].tool_executor = executor
    sys.modules["tools"].tool_search = search
    assert tc.install_argument_repair() and tc.install_direct_tools(frozenset({"office_exec"}))
    tool_name = "office_exec"          # what Hermes's caller holds; the reader looks it up
    assert executor._parse_tool_arguments('{"a": 1}}') == ({"a": 1}, None)
    tool_name = "execute_code"         # noqa: F841 - another tool: left to Hermes
    assert executor._parse_tool_arguments('{"a": 1}}') == _strict('{"a": 1}}')
    visible, _ = search.classify_tools(_defs("office_exec"))
    assert visible[0]["function"]["name"] == "office_exec"
    assert not tc.install_direct_tools(frozenset())


def test_install_without_hermes_is_a_no_op(monkeypatch):
    monkeypatch.setitem(sys.modules, "agent.tool_executor", None)
    monkeypatch.setitem(sys.modules, "tools.tool_search", None)
    assert tc.install_argument_repair() is False
    assert tc.install_direct_tools() is False


def test_guide_fits_a_prompt_section():
    text = tc.guide(tc.DIRECT_TOOLS)
    assert "office_exec, office_status are in your tool list" in text and len(text) < 4000
    assert "in your tool list" not in tc.guide(())


def test_plugin_registers_the_hook_and_manifest_says_so():
    source = (PLUGIN / "__init__.py").read_text(encoding="utf-8")
    assert 'register_hook("pre_tool_call", toolcalls.on_pre_tool_call)' in source
    assert "toolcalls.normalize_exec_args" in source
    manifest = (PLUGIN / "plugin.yaml").read_text(encoding="utf-8")
    assert "provides_hooks:\n  - pre_tool_call" in manifest
