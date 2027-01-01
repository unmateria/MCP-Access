"""
Reports from scratch, group levels, and header/footer sections.
"""

from contextlib import contextmanager
from typing import Any, Optional

from .constants import AC_FORM, AC_REPORT, AC_SAVE_NO
from .controls import (
    _get_design_obj, _get_indexed, _get_section_obj, _has_section, _open_in_design,
)
from .core import _Session, invalidate_object_caches

MAX_GROUP_LEVELS = 10

# Header section number and the command that toggles the pair (acCmdFormHdrFtr,
# acCmdReportHdrFtr, acCmdPageHdrFtr).  The footer is the next section.
_PAIRS = {
    "header_footer": (1, {"form": 36, "report": 37}),
    "page_header_footer": (3, {"form": 182, "report": 182}),
}

_GROUP_ON = ("each_value", "prefix_characters", "year", "quarter", "month", "week",
             "day", "hour", "minute", "interval")
_KEEP_TOGETHER = ("no", "whole_group", "with_first_detail")
_SORT_ORDER = ("asc", "desc")


def _section_name(object_type: str, number: int) -> str:
    """Name of a section, as the `section` argument of the other tools takes it."""
    if number == 0:
        return "Detail"
    part = "Header" if number % 2 else "Footer"
    if number <= 2:
        return ("Form" if object_type == "form" else "Report") + part
    if number <= 4:
        return "Page" + part
    return f"GroupLevel{(number - 3) // 2}{part}"


def _read_group_level(report: Any, level: int) -> Optional[dict]:
    """A group level as a dict, or None if the report doesn't have it."""
    import pythoncom

    try:
        group = _get_indexed(report, "GroupLevel", level)
        expression = group.ControlSource
    except pythoncom.com_error:
        return None
    return {
        "level": level,
        "expression": expression,
        "sort_order": _SORT_ORDER[bool(group.SortOrder)],
        "group_on": _GROUP_ON[group.GroupOn],
        "group_interval": group.GroupInterval,
        "keep_together": _KEEP_TOGETHER[group.KeepTogether],
        "header_section": 5 + 2 * level if group.GroupHeader else None,
        "footer_section": 6 + 2 * level if group.GroupFooter else None,
    }


def describe_sections(obj: Any, object_type: str) -> dict:
    """The sections a form/report really has, and the group levels of a report."""
    last = 4 if object_type == "form" else 4 + 2 * MAX_GROUP_LEVELS
    result: dict = {"sections": [
        _section_name(object_type, n) for n in range(last + 1) if _has_section(obj, n)]}
    if object_type == "report":
        levels = (_read_group_level(obj, n) for n in range(MAX_GROUP_LEVELS))
        result["group_levels"] = [level for level in levels if level]
    return result


def set_header_footer(app: Any, obj: Any, object_type: str, pair: str, wanted: bool) -> bool:
    """Turns a header/footer pair of the active Design view on or off.

    The command is a toggle, so it only runs if needed.  Returns whether it did.
    """
    header, commands = _PAIRS[pair]
    if _has_section(obj, header) == wanted:
        return False
    app.RunCommand(commands[object_type])
    if _has_section(obj, header) != wanted:
        raise RuntimeError(f"Access did not turn {pair} {'on' if wanted else 'off'}")
    return True


@contextmanager
def _all_or_nothing_design(app: Any, object_type: str, object_name: str):
    """Design view of an object, whose changes are discarded if the block fails.

    Edits that were already pending are the user's: they are saved first.  The
    changes need an explicit Save: Access doesn't notice some of them
    (FormatCondition.Modify), and closing with acSaveYes would lose those.
    """
    ac_type = AC_FORM if object_type == "form" else AC_REPORT
    _open_in_design(app, object_type, object_name)
    try:
        app.DoCmd.Save(ac_type, object_name)
        yield _get_design_obj(app, object_type, object_name)
        app.DoCmd.Save(ac_type, object_name)
    finally:
        app.DoCmd.Close(ac_type, object_name, AC_SAVE_NO)
        invalidate_object_caches(object_type, object_name)


def ac_create_report(
    db_path: str, report_name: str, record_source: Optional[str] = None,
    report_header: Optional[bool] = None, page_header: Optional[bool] = None,
) -> dict:
    """Creates an empty report.

    CreateReport() copies the sections of the database's template report, if it
    has one; a blank report has a Page Header/Footer.  None leaves them as created.
    """
    from .code import create_design_object

    def configure(app: Any, report: Any) -> dict:
        for pair, wanted in (("header_footer", report_header),
                             ("page_header_footer", page_header)):
            if wanted is not None:
                set_header_footer(app, report, "report", pair, wanted)
        result: dict = {}
        if record_source is not None:
            report.RecordSource = record_source
            result["record_source"] = record_source
        return {**result, **describe_sections(report, "report")}

    return create_design_object(db_path, "report", report_name, configure)


def _choice(name: str, value: Optional[str], valid: tuple) -> Optional[int]:
    if value is None:
        return None
    if value not in valid:
        raise ValueError(f"{name} must be one of {list(valid)}")
    return valid.index(value)


def ac_create_group_level(
    db_path: str, report_name: str, expression: str,
    header: bool = False, footer: bool = False,
    sort_order: Optional[str] = None, group_on: Optional[str] = None,
    group_interval: Optional[int] = None, keep_together: Optional[str] = None,
) -> dict:
    """Groups or sorts a report, after its existing group levels."""
    if not expression.strip():
        raise ValueError("expression is required")
    props = {
        "SortOrder": _choice("sort_order", sort_order, _SORT_ORDER),
        "GroupOn": _choice("group_on", group_on, _GROUP_ON),
        "GroupInterval": group_interval,
        "KeepTogether": _choice("keep_together", keep_together, _KEEP_TOGETHER),
    }
    app = _Session.connect(db_path)
    with _all_or_nothing_design(app, "report", report_name) as report:
        level = app.CreateGroupLevel(report_name, expression, header, footer)
        group = _get_indexed(report, "GroupLevel", level)
        for name, value in props.items():
            if value is not None:
                try:
                    setattr(group, name, value)
                except Exception as exc:
                    raise ValueError(f"Nothing was added: could not set {name}: {exc}")
        return {"report": report_name, "added": _read_group_level(report, level),
                **describe_sections(report, "report")}


def ac_set_header_footer(
    db_path: str, object_type: str, object_name: str,
    header_footer: Optional[bool] = None, page_header_footer: Optional[bool] = None,
    confirm: bool = False,
) -> dict:
    """Turns the header/footer pairs of a form/report on or off."""
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")
    wanted = {pair: value for pair, value in (
        ("header_footer", header_footer),
        ("page_header_footer", page_header_footer)) if value is not None}
    if not wanted:
        raise ValueError("Pass header_footer and/or page_header_footer")

    app = _Session.connect(db_path)
    with _all_or_nothing_design(app, object_type, object_name) as obj:
        lost: list[str] = []
        for pair, value in wanted.items():
            header = _PAIRS[pair][0]
            if not value and _has_section(obj, header):
                for number in (header, header + 1):
                    controls = _get_section_obj(obj, number).Controls
                    lost += [controls.Item(i).Name for i in range(controls.Count)]
        if lost and not confirm:
            raise ValueError(
                f"Nothing was changed: this would also delete the controls {lost}. "
                f"confirm=true is required.")
        changed = [pair for pair, value in wanted.items()
                   if set_header_footer(app, obj, object_type, pair, value)]
        result = {"object": object_name, "type": object_type, "changed": changed}
        if lost:
            result["deleted_controls"] = lost
        return {**result, **describe_sections(obj, object_type)}
