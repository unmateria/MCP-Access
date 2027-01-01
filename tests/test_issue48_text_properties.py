"""
Issue #48: text for a String property (Caption, Tag...) was coerced, so a
button with Caption "No" showed "False".

Reads the registered Access type library; does not start Access.

    python -m pytest tests/test_issue48_text_properties.py
"""

import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import build_form, controls, helpers, properties     # noqa: E402

needs_typelib = pytest.mark.skipif(
    not helpers._text_property_names(), reason="Access is not installed")


class Obj:
    """Stands in for a control, form or section: remembers what was set."""


@needs_typelib
@pytest.mark.parametrize("name", [
    "Caption", "Tag", "ControlTipText", "StatusBarText", "DefaultValue",
    "Format", "ColumnWidths", "caption"])
@pytest.mark.parametrize("text", ["No", "Yes", "0", "-1", "007", "1.10"])
def test_text_property_keeps_its_text(name, text):
    assert helpers.coerce_named_prop(name, text) == text


@needs_typelib
@pytest.mark.parametrize("name,text,expected", [
    ("Visible", "false", False), ("Visible", "-1", True), ("Width", "300", 300),
    ("BackColor", "255", 255), ("Value", "7", 7), ("NoSuchProperty", "7", 7)])
def test_other_properties_are_still_coerced(name, text, expected):
    result = helpers.coerce_named_prop(name, text)
    assert result == expected and type(result) is type(expected)


def test_without_a_type_library_everything_is_coerced(monkeypatch):
    monkeypatch.setattr(helpers, "_text_property_names", frozenset)
    assert helpers.coerce_named_prop("Caption", "No") is False


@needs_typelib
def test_the_tools_use_it(monkeypatch):
    ctrl, form = Obj(), Obj()
    form.Controls = lambda name: ctrl
    monkeypatch.setattr(controls._Session, "connect", lambda *a, **k: Obj())
    for name in ("_open_in_design", "_save_and_close", "invalidate_object_caches"):
        monkeypatch.setattr(controls, name, lambda *a, **k: None)
    monkeypatch.setattr(controls, "_get_design_obj", lambda *a: form)
    monkeypatch.setattr(controls, "_attach_lint", lambda result, *a, **k: result)
    props = {"Caption": "No", "Visible": "false"}

    def check(obj):
        assert (obj.Caption, obj.Visible) == ("No", False)
        del obj.Caption, obj.Visible

    controls.ac_set_control_props("db", "form", "f", "c", props)
    check(ctrl)
    controls.ac_set_multiple_controls("db", "form", "f", [{"name": "c", "props": props}])
    check(ctrl)
    controls.ac_set_form_property("db", "form", "f", props)
    check(form)
    assert build_form._apply_props(ctrl, props) == {}
    check(ctrl)


class Dao:
    """A Database/Field whose existing properties are {name: DAO type}."""

    def __init__(self, **types):
        self.types = types

    def Properties(self, name):
        prop = Obj()
        prop.Type = self.types[name]     # KeyError = property doesn't exist
        return prop


@needs_typelib
def test_dao_type_decides_then_prop_type_then_name():
    dao = properties._coerce_dao
    owner = Dao(AppTitle=10, AllowBypassKey=1)
    assert dao(owner, "AppTitle", "007") == "007"
    assert dao(owner, "AllowBypassKey", "false") is False
    assert dao(owner, "NewText", "0", 10) == "0"
    assert dao(owner, "NewFlag", "0", 1) is False
    assert dao(owner, "Caption", "No") == "No"       # new field Caption
    assert dao(owner, "NewFlag", "no") is False


@pytest.mark.parametrize("name", ["AppTitle", "Description"])
@pytest.mark.parametrize("text", ["No", "2026"])
def test_new_dao_text_property_keeps_its_text(name, text):
    assert properties._coerce_dao(Dao(), name, text) == text
    assert properties._infer_db_type(text) == properties._DB_TEXT
