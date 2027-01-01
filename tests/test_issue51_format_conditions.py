"""
Issue #51: list, add and delete conditional formatting rules without VBA.

Pure Python: a fake Access, no COM server started.

    python -m pytest tests/test_issue51_format_conditions.py
"""

import json
import os
import sys
from contextlib import contextmanager

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import dispatcher, format_conditions as fc           # noqa: E402
from mcp_access.tools import coerce_arguments                       # noqa: E402


class Rule:
    def __init__(self, owner, kind, operator=0, expression1="", expression2=""):
        self.__dict__.update(
            owner=owner, Type=kind, Operator=operator, Expression1=expression1,
            Expression2=expression2, BackColor=16777215, ForeColor=0, FontBold=False,
            FontItalic=False, FontUnderline=False, Enabled=True, ShowBarOnly=False,
            ShortestBarLimit=0, ShortestBarValue=expression1, LongestBarLimit=0,
            LongestBarValue="")

    def __setattr__(self, name, value):
        if value == "bad":
            raise RuntimeError("Type mismatch")
        self.__dict__[name] = value

    def Delete(self):
        self.owner.rules.remove(self)

    def Modify(self, kind, operator=0, expression1="", expression2=""):
        self.__dict__.update(Type=kind, Operator=operator, Expression1=expression1,
                             Expression2=expression2)


class Conditions:
    def __init__(self):
        self.rules = []

    Count = property(lambda self: len(self.rules))

    def Item(self, index):
        return self.rules[index]

    def Add(self, *args):
        self.rules.append(Rule(self, *args))
        return self.rules[-1]

    def Delete(self):
        self.rules.clear()


class Control:
    ControlType = 109

    def __init__(self):
        self.FormatConditions = Conditions()


class Label:
    ControlType = 100


@pytest.fixture
def run(monkeypatch):
    controls = {"txtDue": Control(), "lblDue": Label()}
    form = type("Form", (), {"Controls": staticmethod(controls.__getitem__)})
    conditions = controls["txtDue"].FormatConditions

    @contextmanager
    def design(*args):
        """Like closing without saving: a failure brings the old rules back."""
        saved = [(rule, dict(rule.__dict__)) for rule in conditions.rules]
        try:
            yield form
        except Exception:
            conditions.rules[:] = [rule for rule, _ in saved]
            for rule, state in saved:
                rule.__dict__.update(state)
            raise

    monkeypatch.setattr(fc._Session, "connect", lambda *a, **k: None)
    monkeypatch.setattr(fc, "_all_or_nothing_design", design)

    def call(action, control="txtDue", kind="form", **kwargs):
        return fc.ac_manage_format_conditions(
            "db", kind, "frmOrders", control, action, **kwargs)
    call.conditions = conditions
    return call


def test_add_then_list(run):
    added = run("add", rule_type="expression", expression1="[Due]<Date()",
                props={"forecolor": "255", "FontBold": "true"})
    assert added["count"] == 1
    assert added["added"]["expression1"] == "[Due]<Date()"
    assert added["added"]["props"]["ForeColor"] == 255
    assert added["added"]["props"]["FontBold"] is True
    run("add", rule_type="field_value", operator="between", expression1="1", expression2="5")
    rules = run("list")["rules"]
    assert [r["index"] for r in rules] == [0, 1]
    assert rules[0] == added["added"]
    assert (rules[1]["operator"], rules[1]["expression1"], rules[1]["expression2"]) == (
        "between", "1", "5")


@pytest.mark.parametrize("text", ["0", "No", "007", 0])
def test_expressions_stay_text(run, text):
    rule = run("add", rule_type="field_value", operator="equal", expression1=text)["added"]
    assert rule["expression1"] == str(text)


@pytest.mark.parametrize("kwargs,message", [
    ({}, "needs type"),
    ({"rule_type": "colour_scale"}, "needs type"),
    ({"rule_type": "field_value", "expression1": "1"}, "needs operator"),
    ({"rule_type": "field_value", "operator": "between", "expression1": "1"}, "needs expression2"),
    ({"rule_type": "field_value", "operator": "equal"}, "needs expression1"),
    ({"rule_type": "field_value", "operator": "equal", "expression1": "1",
      "expression2": "2"}, "takes no expression2"),
    ({"rule_type": "expression", "expression1": " "}, "needs expression1"),
    ({"rule_type": "expression", "operator": "equal", "expression1": "1"}, "takes no operator"),
    ({"rule_type": "has_focus", "expression1": "1"}, "takes no expression1"),
    ({"rule_type": "has_focus", "props": {"Visible": False}}, "Unknown props"),
    ({"rule_type": "has_focus", "props": {"ShowBarOnly": True}}, "Unknown props"),
    ({"rule_type": "data_bar", "expression1": "1"}, "takes no expression1"),
    ({"rule_type": "data_bar", "props": {"FontBold": True}}, "Unknown props"),
    ({"rule_type": "data_bar", "props": {"ShortestBarLimit": 7}}, "must be one of"),
    ({"rule_type": "data_bar", "props": {"LongestBarLimit": "number"}}, "goes together"),
    ({"rule_type": "data_bar", "props": {"LongestBarValue": "9"}}, "goes together"),
])
def test_wrong_arguments_are_rejected(run, kwargs, message):
    with pytest.raises(ValueError, match=message):
        run("add", **kwargs)
    assert run("list")["count"] == 0


def test_rule_is_removed_when_a_property_fails(run):
    run("add", rule_type="has_focus")
    with pytest.raises(ValueError, match="Nothing was changed"):
        run("add", rule_type="expression", expression1="True", props={"BackColor": "bad"})
    assert [r["type"] for r in run("list")["rules"]] == ["has_focus"]


def test_delete(run):
    for text in ("1", "2", "3"):
        run("add", rule_type="expression", expression1=text)
    result = run("delete", index=1)
    assert (result["deleted"]["expression1"], result["count"]) == ("2", 2)
    for index in (-1, 2):
        with pytest.raises(ValueError, match="No rule"):
            run("delete", index=index)
    with pytest.raises(ValueError, match="needs index"):
        run("delete")
    result = run("delete_all")
    assert [r["expression1"] for r in result["deleted"]] == ["1", "3"]
    assert result["count"] == 0


def test_data_bar(run):
    plain = run("add", rule_type="data_bar")["added"]
    assert plain == {"index": 0, "type": "data_bar", "props": {
        "BackColor": 16777215, "ShowBarOnly": False,
        "ShortestBarLimit": "automatic", "LongestBarLimit": "automatic"}}
    props = {"BackColor": 65280, "ShowBarOnly": True, "ShortestBarLimit": "number",
             "ShortestBarValue": "0", "LongestBarLimit": "percent", "LongestBarValue": "90"}
    assert run("add", rule_type="data_bar", props=props)["added"]["props"] == props
    bar = run.conditions.Item(1)
    assert (bar.ShortestBarLimit, bar.ShortestBarValue, bar.LongestBarLimit) == (1, "0", 2)


def test_warning_for_rules_after_a_data_bar(run):
    assert "warning" not in run("add", rule_type="has_focus")
    assert "warning" not in run("add", rule_type="data_bar")
    assert "after a data bar: [2]" in run("add", rule_type="has_focus")["warning"]
    assert "after a data bar: [2]" in run("list")["warning"]
    assert "after a data bar: [1]" in run("delete", index=0)["warning"]
    assert "warning" not in run("modify", index=0, rule_type="has_focus")


def test_modify_keeps_what_is_not_passed(run):
    for text in ("1", "2", "3"):
        run("add", rule_type="expression", expression1=text, props={"ForeColor": 255})
    before = run("list")["rules"]

    result = run("modify", index=1, props={"FontBold": True})
    assert result["previous"] == before[1]
    assert result["modified"] == {
        **before[1], "props": {**before[1]["props"], "FontBold": True}}

    result = run("modify", index=1, rule_type="field_value", operator="equal", expression1="0")
    assert (result["modified"]["type"], result["modified"]["expression1"]) == ("field_value", "0")
    assert result["modified"]["props"]["ForeColor"] == 255
    rules = run("list")["rules"]
    assert (rules[0], rules[2], len(rules)) == (before[0], before[2], 3)


def test_modify_a_data_bar(run):
    run("add", rule_type="data_bar", props={
        "BackColor": 255, "LongestBarLimit": "number", "LongestBarValue": "9"})
    changed = run("modify", index=0, props={"ShowBarOnly": True})["modified"]["props"]
    assert (changed["BackColor"], changed["LongestBarValue"], changed["ShowBarOnly"]) == (255, "9", True)
    changed = run("modify", index=0, rule_type="data_bar", props={"LongestBarLimit": "automatic"})
    assert changed["modified"]["props"]["LongestBarLimit"] == "automatic"
    with pytest.raises(ValueError, match="Unknown props"):
        run("modify", index=0, props={"FontBold": True})


@pytest.mark.parametrize("kwargs,message", [
    ({"props": {"FontBold": True}}, "needs index"),
    ({"index": 0}, "needs a new test"),
    ({"index": 5, "props": {"FontBold": True}}, "No rule 5"),
    ({"index": 0, "expression1": "2"}, "needs type"),
    ({"index": 0, "rule_type": "has_focus", "props": {"BackColor": "bad"}}, "Nothing was changed"),
])
def test_wrong_modify_changes_nothing(run, kwargs, message):
    run("add", rule_type="expression", expression1="1")
    before = run("list")
    with pytest.raises(ValueError, match=message):
        run("modify", **kwargs)
    assert run("list") == before


def test_reports_have_no_enabled(run):
    """Access refuses to set it there, so a rule couldn't be put back."""
    rule = run("add", kind="report", rule_type="has_focus", props={"FontBold": True})["added"]
    assert "Enabled" not in rule["props"]
    with pytest.raises(ValueError, match="on a report"):
        run("modify", kind="report", index=0, props={"Enabled": False})


def test_a_deleted_rule_can_be_added_again(run):
    run("add", rule_type="data_bar", props={"LongestBarLimit": "number", "LongestBarValue": 50})
    run("add", rule_type="field_value", operator="between", expression1="1", expression2="2")
    before = run("list")["rules"]
    for rule in run("delete_all")["deleted"]:
        rule.pop("index")
        run("add", rule_type=rule.pop("type"), **rule)
    assert run("list")["rules"] == before


def test_control_without_conditional_formatting(run):
    with pytest.raises(ValueError, match="is a Label"):
        run("list", control="lblDue")


def test_client_that_sends_everything_as_text(run):
    name = "access_manage_format_conditions"
    text = dispatcher.call_tool_sync(name, coerce_arguments(name, {
        "db_path": "db", "object_type": "form", "object_name": "frmOrders",
        "control_name": "txtDue", "action": "add", "type": "field_value",
        "operator": "equal", "expression1": "0", "props": '{"Enabled": "false"}'}))
    added = json.loads(text)["added"]
    assert added["expression1"] == "0" and added["props"]["Enabled"] is False
