"""
Conditional formatting: the FormatConditions of a form/report control.
"""

from typing import Any, Optional

from .constants import COM_CTRL_TYPE
from .controls import _get_design_obj, _open_in_design, _save_and_close
from .core import _Session, invalidate_object_caches
from .helpers import coerce_prop

# AcFormatConditionType
_TYPES = {"field_value": 0, "expression": 1, "has_focus": 2}
_TYPE_NAMES = {**{number: name for name, number in _TYPES.items()}, 3: "data_bar"}

# AcFormatConditionOperator
_OPERATORS = {
    "between": 0, "not_between": 1, "equal": 2, "not_equal": 3,
    "greater_than": 4, "less_than": 5,
    "greater_than_or_equal": 6, "less_than_or_equal": 7,
}
_OPERATOR_NAMES = {number: name for name, number in _OPERATORS.items()}
_TWO_VALUE_OPERATORS = ("between", "not_between")

_PROPS = {name.lower(): name for name in (
    "BackColor", "ForeColor", "FontBold", "FontItalic", "FontUnderline", "Enabled")}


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
            ("expression1", expression1, rule_type != "has_focus"),
            ("expression2", expression2, two_values)):
        given = value is not None and str(value).strip() != ""
        if given != wanted:
            what = operator or rule_type
            raise ValueError(f"'{what}' {'needs' if wanted else 'takes no'} {name}")

    args = (_TYPES[rule_type], _OPERATORS.get(operator, 0))
    if rule_type != "has_focus":
        args += (str(expression1),)
    if two_values:
        args += (str(expression2),)
    return args


def _format_props(props: Optional[dict]) -> dict:
    """Validated {property: value}, with the names spelled as Access does."""
    unknown = [key for key in props or {} if key.lower() not in _PROPS]
    if unknown:
        raise ValueError(f"Unknown props {unknown}. Valid: {list(_PROPS.values())}")
    return {_PROPS[key.lower()]: coerce_prop(val) for key, val in (props or {}).items()}


def _read_rule(conditions: Any, index: int) -> dict:
    cond = conditions.Item(index)
    rule: dict = {"index": index, "type": _TYPE_NAMES.get(cond.Type, cond.Type)}
    if rule["type"] == "field_value":
        rule["operator"] = _OPERATOR_NAMES.get(cond.Operator, cond.Operator)
    if rule["type"] in ("field_value", "expression"):
        rule["expression1"] = cond.Expression1
    if rule.get("operator") in _TWO_VALUE_OPERATORS:
        rule["expression2"] = cond.Expression2
    if rule["type"] != "data_bar":
        rule["props"] = {name: getattr(cond, name) for name in _PROPS.values()}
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
        props = _format_props(props)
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
            result["added"] = _add_rule(conditions, args, props)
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
