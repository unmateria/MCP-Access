"""
Issue #50: reports from scratch, group levels and header/footer on/off.

Pure Python: a fake Access, no COM server started.

    python -m pytest tests/test_issue50_reports.py
"""

import os
import sys

import pytest

pythoncom = pytest.importorskip("pythoncom")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import code, controls, sections                      # noqa: E402


class Named:
    def __init__(self, name):
        self.Name = name


class Section:
    def __init__(self, *names):
        self.names = list(names)
        self.Controls = self

    Count = property(lambda self: len(self.names))

    def Item(self, index):
        return Named(self.names[index])


class Group:
    SortOrder, GroupOn, GroupInterval, KeepTogether = False, 0, 1, 0

    def __init__(self, expression, header, footer):
        self.ControlSource, self.GroupHeader, self.GroupFooter = expression, header, footer

    def __setattr__(self, name, value):
        if name == "GroupInterval" and value < 0:
            raise RuntimeError("The setting you entered isn't valid")
        self.__dict__[name] = value


class FakeApp:
    """Access with one form/report in Design view. 36, 37 and 182 are toggles."""

    def __init__(self, *numbers):
        self.sections = {n: Section() for n in (0, *numbers)}
        self.groups, self.commands, self.log = [], [], []
        self.Name, self.DoCmd = "Report1", self

    def indexed(self, obj, prop, index):
        try:
            return (self.sections if prop == "Section" else self.groups)[index]
        except (KeyError, IndexError):
            raise pythoncom.com_error(-2147352567, "Exception occurred.", None, None)

    def RunCommand(self, command):
        self.commands.append(command)
        for number in {36: (1, 2), 37: (1, 2), 182: (3, 4)}[command]:
            if self.sections.pop(number, None) is None:
                self.sections[number] = Section()

    def CreateReport(self):
        return self

    def CreateGroupLevel(self, report, expression, header, footer):
        self.groups.append(Group(expression, header, footer))
        level = len(self.groups) - 1
        for wanted, number in ((header, 5 + 2 * level), (footer, 6 + 2 * level)):
            if wanted:
                self.sections[number] = Section()
        return level

    def Close(self, ac_type, name, save):
        assert save == sections.AC_SAVE_NO
        self.log.append("close")

    def Save(self, *args):
        self.log.append("save")

    def Rename(self, *args):
        pass


@pytest.fixture
def access(monkeypatch):
    def start(*numbers, exists=False):
        app = FakeApp(*numbers)
        for module in (code, sections):
            monkeypatch.setattr(module._Session, "connect", lambda *a, **k: app)
        for module in (controls, sections):
            monkeypatch.setattr(module, "_get_indexed", app.indexed)
        monkeypatch.setattr(sections, "_open_in_design", lambda *a: None)
        monkeypatch.setattr(sections, "_get_design_obj", lambda *a: app)
        monkeypatch.setattr(sections, "invalidate_object_caches", lambda *a: None)
        monkeypatch.setattr(code, "invalidate_all_caches", lambda: None)
        monkeypatch.setattr(code, "_object_exists", lambda *a: exists)
        return app
    return start


@pytest.mark.parametrize("template", [(), (3, 4), (1, 2), (1, 2, 3, 4)])
@pytest.mark.parametrize("report_header", [None, True, False])
@pytest.mark.parametrize("page_header", [None, True, False])
def test_create_report_has_what_was_asked_for(access, template, report_header, page_header):
    access(*template)
    made = sections.ac_create_report(
        "db", "rptOrders", report_header=report_header, page_header=page_header)["sections"]
    assert ("ReportHeader" in made) is ((1 in template) if report_header is None else report_header)
    assert ("PageFooter" in made) is ((3 in template) if page_header is None else page_header)


@pytest.mark.parametrize("create", [sections.ac_create_report, code.ac_create_form])
def test_existing_name_is_refused(access, create):
    access(exists=True)
    with pytest.raises(ValueError, match="already exists"):
        create("db", "Orders")


def test_group_levels(access):
    app = access(3, 4)
    sections.ac_create_group_level("db", "rptOrders", "Region")
    result = sections.ac_create_group_level(
        "db", "rptOrders", "=Year([OrderDate])", header=True, footer=True,
        sort_order="desc", group_on="prefix_characters", group_interval=3,
        keep_together="whole_group")
    assert result["added"] == {
        "level": 1, "expression": "=Year([OrderDate])", "sort_order": "desc",
        "group_on": "prefix_characters", "group_interval": 3,
        "keep_together": "whole_group", "header_section": 7, "footer_section": 8}
    assert (app.groups[1].SortOrder, app.groups[1].GroupOn, app.groups[1].KeepTogether) == (1, 1, 1)
    assert result["group_levels"][0]["header_section"] is None
    assert result["sections"] == ["Detail", "PageHeader", "PageFooter",
                                  "GroupLevel2Header", "GroupLevel2Footer"]
    assert app.log == ["save", "save", "close"] * 2


def test_group_level_is_discarded_when_a_property_fails(access):
    app = access()
    with pytest.raises(ValueError, match="Nothing was added"):
        sections.ac_create_group_level("db", "rptOrders", "Region", group_interval=-1)
    assert app.log == ["save", "close"]      # only what was there before


@pytest.mark.parametrize("kwargs", [
    {"sort_order": "up"}, {"group_on": "decade"}, {"keep_together": "yes"}])
def test_wrong_group_options(access, kwargs):
    app = access()
    with pytest.raises(ValueError, match="must be one of"):
        sections.ac_create_group_level("db", "rptOrders", "Region", **kwargs)
    assert app.groups == [] and app.log == []


def test_header_footer_runs_the_toggle_only_if_needed(access):
    app = access(1, 2)
    result = sections.ac_set_header_footer(
        "db", "form", "frmOrders", header_footer=True, page_header_footer=True)
    assert (result["changed"], app.commands) == (["page_header_footer"], [182])
    assert result["sections"] == ["Detail", "FormHeader", "FormFooter", "PageHeader", "PageFooter"]


def test_turning_off_a_pair_with_controls_needs_confirm(access):
    app = access(1, 2, 3, 4)
    app.sections[2] = Section("txtTotal", "lblTotal")
    off = {"header_footer": False, "page_header_footer": False}
    with pytest.raises(ValueError, match="txtTotal.*confirm=true"):
        sections.ac_set_header_footer("db", "report", "rptOrders", **off)
    assert app.commands == [] and app.log == ["save", "close"]
    result = sections.ac_set_header_footer("db", "report", "rptOrders", confirm=True, **off)
    assert result["deleted_controls"] == ["txtTotal", "lblTotal"]
    assert result["sections"] == ["Detail"] and app.commands == [37, 182]


def test_header_footer_needs_something_to_do(access):
    access()
    with pytest.raises(ValueError, match="Pass header_footer"):
        sections.ac_set_header_footer("db", "form", "frmOrders")


def test_every_section_name_is_accepted_back():
    for object_type in ("form", "report"):
        for number in range(25):
            name = sections._section_name(object_type, number)
            assert controls._resolve_section(name) == number
