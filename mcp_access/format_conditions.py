"""
Conditional formatting: the FormatConditions of a form/report control.
"""

from typing import Any, Optional

from .constants import COM_CTRL_TYPE
from .core import _Session
from .helpers import coerce_prop
from .sections import _all_or_nothing_design

# AcFormatConditionType
_TYPES = {"field_value": 0, "expression": 1, "has_focus": 2, "data_bar": 3}
_TYPE_NAMES = {number: name for name, number in _TYPES.items()}

# AcFormatConditionOperator
_OPERATORS = {
    "between": 0, "not_between": 1, "equal": 2, "not_equal": 3,
    "greater_than": 4, "less_than": 5,
    "greater_than_or_equal": 6, "less_than_or_equal": 7,
}
_OPERATOR_NAMES = {number: name for name, number in _OPERATORS.items()}
_TWO_VALUE_OPERATORS = ("between", "not_between")

_PROPS = ("BackColor", "ForeColor", "FontBold", "FontItalic", "FontUnderline", "Enabled")
_BAR_PROPS = ("BackColor", "ShowBarOnly", "ShortestBarLimit", "ShortestBarValue",
              "LongestBarLimit", "LongestBarValue")
_BAR_LIMITS = ("automatic", "number", "percent")     # AcFormatBarLimits


def _add_arguments(rule_type: Optional[str], operator: Optional[str],
                   expression1: Any, expression2: Any) -> tuple:
    """Arguments for FormatConditions.Add.

    Checked here because Access reports a missing expression as "wrong number
    of arguments", and drops one it doesn't need without saying so.
    """
    if rule_type not in _TYPES:
        raise ValueError(f"add needs type: one of {list(_TYPES)}")
    two_values = operator in _TWO_VALUE_OPERATORS
    if rule_type == "field_value":
        if operator not in _OPERATORS:
            raise ValueError(f"field_value needs operator: one of {list(_OPERATORS)}")
    elif operator is not None:
        raise ValueError(f"type '{rule_type}' takes no operator")

    for name, value, wanted in (
            ("expression1", expression1, rule_type in ("field_value", "expression")),
            ("expression2", expression2, two_values)):
        given = value is not None and str(value).strip() != ""
        if given != wanted:
            what = operator or rule_type
            raise ValueError(f"'{what}' {'needs' if wanted else 'takes no'} {name}")

    args = (_TYPES[rule_type], _OPERATORS.get(operator, 0))
    if rule_type == "data_bar":
        args += ("0",)      # Add fails without one, but the bar doesn't use it
    elif rule_type != "has_focus":
        args += (str(expression1),)
    if two_values:
        args += (str(expression2),)
    return args


def _valid_props(rule_type: str, object_type: str) -> tuple:
    if rule_type == "data_bar":
        return _BAR_PROPS
    # Access refuses to set Enabled on a report
    return _PROPS if object_type == "form" else tuple(p for p in _PROPS if p != "Enabled")


def _format_props(rule_type: str, object_type: str, props: Optional[dict]) -> dict:
    """Validated {property: value}, with the names spelled as Access does."""
    props = props or {}
    valid = _valid_props(rule_type, object_type)
    names = {name.lower(): name for name in valid}
    unknown = [key for key in props if key.lower() not in names]
    if unknown:
        raise ValueError(
            f"Unknown props {unknown} for {rule_type} on a {object_type}. Valid: {list(valid)}")
    result = {names[key.lower()]: val for key, val in props.items()}
    if rule_type == "data_bar":
        return _bar_props(result)
    return {name: coerce_prop(val) for name, val in result.items()}


def _bar_props(props: dict) -> dict:
    """Checked here because Access takes any limit, and then draws no bar."""
    result = {name: coerce_prop(val) for name, val in props.items()
              if name in ("BackColor", "ShowBarOnly")}
    for end in ("Shortest", "Longest"):
        limit = props.get(f"{end}BarLimit", "automatic")
        value = str(props.get(f"{end}BarValue", "")).strip()
        if limit not in _BAR_LIMITS:
            raise ValueError(f"{end}BarLimit must be one of {list(_BAR_LIMITS)}")
        if (limit == "automatic") == bool(value):
            raise ValueError(
                f"{end}BarValue goes together with {end}BarLimit 'number' or 'percent'")
        if f"{end}BarLimit" in props:
            result[f"{end}BarLimit"] = _BAR_LIMITS.index(limit)
        if value:
            result[f"{end}BarValue"] = value
    return result


def _read_bar_props(cond: Any) -> dict:
    """In the form that `add` takes."""
    props = {"BackColor": cond.BackColor, "ShowBarOnly": cond.ShowBarOnly}
    for end in ("Shortest", "Longest"):
        limit = getattr(cond, f"{end}BarLimit")
        props[f"{end}BarLimit"] = (
            _BAR_LIMITS[limit] if limit in range(len(_BAR_LIMITS)) else limit)
        if limit:
            props[f"{end}BarValue"] = getattr(cond, f"{end}BarValue")
    return props


def _read_rule(conditions: Any, index: int, object_type: str) -> dict:
    cond = conditions.Item(index)
    rule: dict = {"index": index, "type": _TYPE_NAMES.get(cond.Type, cond.Type)}
    if rule["type"] == "field_value":
        rule["operator"] = _OPERATOR_NAMES.get(cond.Operator, cond.Operator)
    if rule["type"] in ("field_value", "expression"):
        rule["expression1"] = cond.Expression1
    if rule.get("operator") in _TWO_VALUE_OPERATORS:
        rule["expression2"] = cond.Expression2
    if rule["type"] == "data_bar":
        rule["props"] = _read_bar_props(cond)
    else:
        rule["props"] = {
            name: getattr(cond, name) for name in _valid_props(rule["type"], object_type)}
    return rule


def _read_rules(conditions: Any, object_type: str) -> list[dict]:
    return [_read_rule(conditions, i, object_type) for i in range(conditions.Count)]


def _get_conditions(obj: Any, control_name: str) -> Any:
    try:
        ctrl = obj.Controls(control_name)
    except Exception as exc:
        raise ValueError(f"Control '{control_name}' not found: {exc}")
    try:
        return ctrl.FormatConditions
    except Exception:
        kind = COM_CTRL_TYPE.get(ctrl.ControlType, ctrl.ControlType)
        raise ValueError(
            f"Only text boxes and combo boxes have conditional formatting; "
            f"'{control_name}' is a {kind}") from None


def _add_rule(conditions: Any, args: tuple) -> Any:
    try:
        return conditions.Add(*args)
    except Exception as exc:
        raise RuntimeError(
            f"Access rejected the rule. The control has {conditions.Count} already, "
            f"and the maximum is about 50. Access said: {exc}")


def _set_props(cond: Any, props: dict) -> None:
    for name, value in props.items():
        try:
            setattr(cond, name, value)
        except Exception as exc:
            raise ValueError(f"Nothing was changed: could not set {name}={value!r}: {exc}")


def _ignored_rules(rules: list[dict]) -> list[int]:
    """Rules that Access never applies, because they come after a data bar."""
    types = [rule["type"] for rule in rules]
    if "data_bar" not in types:
        return []
    return [i for i in range(types.index("data_bar"), len(types)) if types[i] != "data_bar"]


def ac_manage_format_conditions(
    db_path: str, object_type: str, object_name: str, control_name: str,
    action: str, rule_type: Optional[str] = None, operator: Optional[str] = None,
    expression1: Optional[str] = None, expression2: Optional[str] = None,
    props: Optional[dict] = None, index: Optional[int] = None,
) -> dict:
    """Lists, adds, modifies or deletes the conditional formatting rules of a control.

    `modify` keeps the position of the rule, and whatever is not passed: the test
    (type, operator and expressions, which go together) and each of the props.
    Changed and deleted rules are returned as they were, so they can be put back.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")
    if action not in ("list", "add", "modify", "delete", "delete_all"):
        raise ValueError("action must be list, add, modify, delete or delete_all")
    if action in ("modify", "delete") and index is None:
        raise ValueError(f"{action} needs index (see action=list)")
    new_test = any(v is not None for v in (rule_type, operator, expression1, expression2))
    if action == "modify" and not new_test and not props:
        raise ValueError("modify needs a new test (type...) and/or props")
    if action == "add" or (action == "modify" and new_test):
        args = _add_arguments(rule_type, operator, expression1, expression2)
        props = _format_props(rule_type, object_type, props)

    app = _Session.connect(db_path)
    with _all_or_nothing_design(app, object_type, object_name) as obj:
        conditions = _get_conditions(obj, control_name)
        before = _read_rules(conditions, object_type)
        if action in ("modify", "delete") and not 0 <= index < len(before):
            raise ValueError(
                f"No rule {index}: '{control_name}' has {len(before)}, counted from 0")
        if action == "add":
            _set_props(_add_rule(conditions, args), props)
        elif action == "modify":
            cond, old_type = conditions.Item(index), before[index]["type"]
            if not new_test:
                props = _format_props(old_type, object_type, props)
            elif not rule_type == old_type == "data_bar":
                cond.Modify(*args)
            _set_props(cond, props)
        elif action == "delete":
            conditions.Item(index).Delete()
        elif action == "delete_all":
            conditions.Delete()
        rules = _read_rules(conditions, object_type)

    result: dict = {"control": control_name, "action": action}
    if action == "list":
        result["rules"] = rules
    elif action == "add":
        result["added"] = rules[-1]
    elif action == "modify":
        result["modified"] = rules[index]
        result["previous"] = before[index]
    else:
        result["deleted"] = before if action == "delete_all" else before[index]
    result["count"] = len(rules)
    ignored = _ignored_rules(rules)
    if ignored:
        result["warning"] = (
            f"Access does not apply these rules, because they come after a data bar: "
            f"{ignored}. Delete the data bar and add it again, to make it the last one.")
    return result
