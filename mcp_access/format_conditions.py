"""
Conditional formatting: the FormatConditions of a form/report control.
"""

from typing import Any, Optional

from .constants import COM_CTRL_TYPE
from .controls import _get_design_obj, _open_in_design, _save_and_close
from .core import _Session, invalidate_object_caches
from .helpers import coerce_prop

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


def _format_props(rule_type: str, props: Optional[dict]) -> dict:
    """Validated {property: value}, with the names spelled as Access does."""
    props = props or {}
    valid = _BAR_PROPS if rule_type == "data_bar" else _PROPS
    names = {name.lower(): name for name in valid}
    unknown = [key for key in props if key.lower() not in names]
    if unknown:
        raise ValueError(f"Unknown props {unknown} for {rule_type}. Valid: {list(valid)}")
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
        if value:
            result[f"{end}BarLimit"] = _BAR_LIMITS.index(limit)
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


def _read_rule(conditions: Any, index: int) -> dict:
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
        rule["props"] = {name: getattr(cond, name) for name in _PROPS}
    return rule


def _add_rule(conditions: Any, args: tuple, props: dict) -> dict:
    count = conditions.Count
    try:
        cond = conditions.Add(*args)
    except Exception as exc:
        raise RuntimeError(
            f"Access rejected the rule. The control has {count} already, "
            f"and the maximum is about 50. Access said: {exc}")
    try:
        for name, value in props.items():
            setattr(cond, name, value)
    except Exception as exc:
        cond.Delete()
        raise ValueError(f"Nothing was added: could not set {name}={value!r}: {exc}")
    return _read_rule(conditions, count)


def ac_manage_format_conditions(
    db_path: str, object_type: str, object_name: str, control_name: str,
    action: str, rule_type: Optional[str] = None, operator: Optional[str] = None,
    expression1: Optional[str] = None, expression2: Optional[str] = None,
    props: Optional[dict] = None, index: Optional[int] = None,
) -> dict:
    """Lists, adds or deletes the conditional formatting rules of a control.

    Deletions return the deleted rules, so they can be added again.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")
    if action not in ("list", "add", "delete", "delete_all"):
        raise ValueError("action must be list, add, delete or delete_all")
    if action == "add":
        args = _add_arguments(rule_type, operator, expression1, expression2)
        props = _format_props(rule_type, props)
    if action == "delete" and index is None:
        raise ValueError("delete needs index (see action=list)")

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    try:
        try:
            ctrl = _get_design_obj(app, object_type, object_name).Controls(control_name)
        except Exception as exc:
            raise ValueError(f"Control '{control_name}' not found in '{object_name}': {exc}")
        try:
            conditions = ctrl.FormatConditions
        except Exception:
            kind = COM_CTRL_TYPE.get(ctrl.ControlType, ctrl.ControlType)
            raise ValueError(
                f"Only text boxes and combo boxes have conditional formatting; "
                f"'{control_name}' is a {kind}") from None

        result: dict = {"control": control_name, "action": action}
        if action == "add":
            after_bar = rule_type != "data_bar" and any(
                conditions.Item(i).Type == _TYPES["data_bar"] for i in range(conditions.Count))
            result["added"] = _add_rule(conditions, args, props)
            if after_bar:
                result["warning"] = (
                    "Access does not apply this rule, because it comes after a data bar. "
                    "Delete the data bar and add it again: it will then be the last one.")
        else:
            rules = [_read_rule(conditions, i) for i in range(conditions.Count)]
            if action == "list":
                result["rules"] = rules
            elif action == "delete_all":
                conditions.Delete()
                result["deleted"] = rules
            elif 0 <= index < len(rules):
                conditions.Item(index).Delete()
                result["deleted"] = rules[index]
            else:
                raise ValueError(
                    f"No rule {index}: '{control_name}' has {len(rules)}, counted from 0")
        result["count"] = conditions.Count
        return result
    finally:
        _save_and_close(app, object_type, object_name)
        invalidate_object_caches(object_type, object_name)
