"""
Controls: parsing, listing, design-view manipulation, export/import text.
"""

import os
import re
import tempfile
from typing import Any, Optional

from .core import (
    AC_TYPE, _Session, _parsed_controls_cache, log,
    invalidate_object_caches, invalidate_all_caches,
)
from .constants import (
    CTRL_TYPE, CONTAINER_TYPES, AC_CONTROL_TYPE_NAMES,
    AC_DESIGN, AC_FORM, AC_REPORT, AC_SAVE_YES, AC_SAVE_NO,
    CTRL_TYPE_BY_NAME, SECTION_MAP, COM_CTRL_TYPE,
)
from .helpers import (
    coerce_named_prop, coerce_prop, serialize_value, read_tmp, write_tmp,
    join_wrapped_value, decode_access_escapes, text_matches,
)
from .design_defaults import snap as _snap_grid


# ---------------------------------------------------------------------------
# _parse_controls — extract control blocks from SaveAsText export
# ---------------------------------------------------------------------------

def _parse_controls(form_text: str) -> dict:
    """
    Parses the exported text of a form/report and extracts the control blocks.
    Returns a dict with:
      controls       — list of controls with their properties and position in the text
      form_indent    — indentation of the "Begin Form/Report" line
      ctrl_indent    — (legacy, kept for compatibility) indent of the first control found
      form_begin_idx — 0-based index of the "Begin Form/Report" line
      form_end_idx   — 0-based index of the "End" that closes the Form/Report block

    Access export structure:
      Begin Form              <- form level
          Begin               <- defaults block (contains Begin Label, Begin CommandButton with default props)
          End
          Begin Section       <- section (Detail, FormHeader, FormFooter)
              ...
              Begin           <- control container within the section
                  Begin Label <- REAL CONTROL (has Name =, ControlType =, etc.)
                  End
                  Begin CommandButton
                  End
              End
          End
          Begin ClassModule   <- VBA code of the form
          End
      End Form

    The parser looks for controls WITHIN sections, identifying them by having
    a known type (Begin <TypeName>) where TypeName is a value from CTRL_TYPE.
    """
    lines = form_text.splitlines(keepends=True)
    result: dict = {
        "controls": [],
        "form_indent": "",
        "ctrl_indent": "",
        "form_begin_idx": -1,
        "form_end_idx": -1,
    }

    # Set of type names for fast detection
    ctrl_type_names = {v for v in CTRL_TYPE.values()}

    # 1. Locate "Begin Form" or "Begin Report"
    for i, line in enumerate(lines):
        s = line.rstrip("\r\n").lstrip()
        if re.match(r"^Begin\s+(Form|Report)\s*$", s, re.IGNORECASE):
            raw = line.rstrip("\r\n")
            result["form_indent"] = raw[: len(raw) - len(raw.lstrip())]
            result["form_begin_idx"] = i
            break

    if result["form_begin_idx"] == -1:
        return result

    form_begin = result["form_begin_idx"]

    # 2. Find the "End" that closes the Form/Report block (depth tracking)
    #    Important: detect both "Begin ..." and "Property = Begin" (e.g.: NameMap = Begin)
    #    para que sus "End" correspondientes no desbalanceen el contador de profundidad.
    depth = 0
    for i in range(form_begin, len(lines)):
        s = lines[i].rstrip("\r\n").lstrip()
        if re.match(r"^Begin\b", s) or re.match(r"^\w+\s*=\s*Begin\s*$", s):
            depth += 1
        elif s == "End":
            depth -= 1
            if depth == 0:
                result["form_end_idx"] = i
                break

    if result["form_end_idx"] == -1:
        return result

    # 3. Scan ALL "Begin <TypeName>" blocks inside the form/report
    #    where TypeName matches a known control type.
    #    Controls can be at any depth within sections.
    i = form_begin + 1
    container_stack: list[tuple[str, int]] = []  # [(name, ctrl_end_idx), ...]
    while i < result["form_end_idx"]:
        # Clean up containers we've already passed
        while container_stack and i > container_stack[-1][1]:
            container_stack.pop()
        raw = lines[i].rstrip("\r\n")
        s = raw.lstrip()
        indent = raw[: len(raw) - len(s)]

        # Skip ClassModule — contains no controls, only VBA
        if re.match(r"^Begin\s+ClassModule\s*$", s, re.IGNORECASE):
            break

        # Detect "Begin <TypeName>" where TypeName is a known control type
        m_ctrl = re.match(r"^Begin\s+(\w+)\s*$", s)
        if m_ctrl and m_ctrl.group(1) in ctrl_type_names:
            ctrl_start = i
            block: list[str] = [lines[i]]
            props: dict[str, str] = {}
            blk_depth = 1
            ctrl_end = i
            j = i + 1
            while j < len(lines):
                bl = lines[j]
                bl_r = bl.rstrip("\r\n")
                bl_s = bl_r.lstrip()
                block.append(bl)
                # Only parse properties at the top level of the control (depth == 1)
                if blk_depth == 1:
                    m_prop = re.match(r"^(\w+)\s*=(.*)", bl_s)
                    if m_prop:
                        # A long value is split across several quoted physical
                        # lines by SaveAsText; reading only the first one
                        # returns a plausible-looking half of the expression.
                        # join_wrapped_value re-assembles it (and is a no-op,
                        # byte for byte, when there is no continuation).
                        # The continuation lines themselves are neither Begin
                        # nor End, so `j` keeps advancing exactly as before and
                        # the depth tracking below is unaffected.
                        val, _last = join_wrapped_value(lines, j, m_prop.group(2))
                        props[m_prop.group(1)] = val
                # Track depth — must include "Property = Begin" (GUID, NameMap,
                # ConditionalFormat, etc.) which open multi-line blocks closed
                # by their own End. Otherwise the control is closed prematurely
                # at the first such End and any controls that follow inside a
                # container Page/OptionGroup are never enumerated.
                if re.match(r"^Begin\b", bl_s) or re.match(r"^\w+\s*=\s*Begin\s*$", bl_s):
                    blk_depth += 1
                elif bl_s == "End":
                    blk_depth -= 1
                    if blk_depth == 0:
                        ctrl_end = j
                        break
                j += 1

            name = props.get("Name", props.get("ControlName", ""))
            try:
                ctype = int(props.get("ControlType", -1))
            except (ValueError, TypeError):
                ctype = -1
            # Modern exports usually omit `ControlType =` (Access drops
            # properties left at their default), which used to leave the
            # caller with control_type = -1 while type_name was correct --
            # a number that could not be fed back to ac_create_control.
            # Resolve it from the `Begin <Type>` token instead.
            # NOTE: for WebBrowser and the two Navigation* controls the
            # SaveAsText number and the AcControlType number CreateControl
            # wants differ; CTRL_TYPE_BY_NAME yields the latter, which is
            # the one that makes the round-trip work.
            if ctype < 0:
                ctype = CTRL_TYPE_BY_NAME.get(m_ctrl.group(1).lower(), -1)

            # Count ConditionalFormat entries in the raw block
            raw_text = "".join(block)
            fmt_count = sum(
                1 for bl in block
                if re.match(r"^\s+ConditionalFormat\d*\s*=\s*Begin\s*$",
                            bl.rstrip("\r\n"))
            )

            # Save ctrl_indent of the first control found (legacy compat)
            if not result["ctrl_indent"] and name:
                result["ctrl_indent"] = indent

            ctrl_entry = {
                "name":           name,
                "control_type":   ctype,
                "type_name":      CTRL_TYPE.get(ctype, m_ctrl.group(1)),
                "caption":        props.get("Caption", ""),
                "control_source": props.get("ControlSource", ""),
                "left":           props.get("Left", ""),
                "top":            props.get("Top", ""),
                "width":          props.get("Width", ""),
                "height":         props.get("Height", ""),
                "visible":        props.get("Visible", ""),
                "start_line":     ctrl_start + 1,  # 1-based
                "end_line":       ctrl_end + 1,     # 1-based inclusive
                "raw_block":      raw_text,
            }
            if fmt_count > 0:
                ctrl_entry["format_conditions"] = fmt_count
            # Decoded twins for the two values that routinely carry octal
            # escapes (\015\012 for a wrapped caption, \042 for a quote).
            # Added ONLY when the value actually contains an escape, so a
            # normal control gains no extra field.
            for prop_key, out_key in (("caption", "caption_text"),
                                      ("control_source", "control_source_text")):
                raw_val = ctrl_entry[prop_key]
                decoded = decode_access_escapes(raw_val)
                if decoded != raw_val:
                    ctrl_entry[out_key] = decoded
            # Annotate parent if inside a container
            if container_stack:
                ctrl_entry["parent"] = container_stack[-1][0]
            result["controls"].append(ctrl_entry)
            if m_ctrl.group(1) in CONTAINER_TYPES:
                container_stack.append((name, ctrl_end))
                i = ctrl_start + 1  # re-scan inside the container
            else:
                i = ctrl_end + 1
            continue

        i += 1

    return result


# ---------------------------------------------------------------------------
# _get_parsed_controls — cache wrapper
# ---------------------------------------------------------------------------

def _get_parsed_controls(db_path: str, object_type: str, object_name: str) -> dict:
    """
    Returns the result of _parse_controls using _parsed_controls_cache.
    If not in cache, exports and parses (and saves in cache for future calls).
    """
    cache_key = f"{object_type}:{object_name}"
    if cache_key not in _parsed_controls_cache:
        # Lazy import to avoid circular dependency with .code module
        from .code import ac_get_code
        text = ac_get_code(db_path, object_type, object_name)
        _parsed_controls_cache[cache_key] = _parse_controls(text)
    return _parsed_controls_cache[cache_key]


# ---------------------------------------------------------------------------
# ac_list_controls / ac_get_control
# ---------------------------------------------------------------------------

# Everything _parse_controls can put in an entry, minus raw_block (which is
# what ac_get_control is for). Used to validate `fields`.
LIST_CONTROL_FIELDS = (
    "name", "control_type", "type_name", "caption", "control_source",
    "left", "top", "width", "height", "visible",
    "start_line", "end_line", "parent", "format_conditions",
    "caption_text", "control_source_text",
)


def ac_list_controls(db_path: str, object_type: str, object_name: str,
                     fields: Optional[list[str]] = None) -> dict:
    """List the controls of a form/report.

    ``fields`` restricts the keys of each entry (e.g.
    ``["name", "type_name", "control_source"]``) — a form with 60 controls is
    mostly geometry nobody reading business logic needs. ``name`` is always
    included; an unknown field raises instead of silently returning blanks.
    Without ``fields`` the output is unchanged.
    """
    if object_type not in ("form", "report"):
        raise ValueError("ac_list_controls only accepts object_type 'form' or 'report'")

    keep: Optional[set] = None
    if fields:
        unknown = [f for f in fields if f not in LIST_CONTROL_FIELDS]
        if unknown:
            raise ValueError(
                f"Unknown field(s) in `fields`: {unknown}. "
                f"Valid fields: {list(LIST_CONTROL_FIELDS)}"
            )
        keep = {"name", *fields}

    parsed = _get_parsed_controls(db_path, object_type, object_name)
    controls = []
    for c in parsed["controls"]:
        if not c.get("name", "").strip():   # exclude controls without a name
            continue
        entry = {k: v for k, v in c.items()
                 if k != "raw_block" and (keep is None or k in keep)}
        controls.append(entry)
    return {
        "count": len(controls),
        "controls": controls,
    }


def ac_get_control(
    db_path: str, object_type: str, object_name: str, control_name: str
) -> dict:
    """
    Returns the full definition (raw_block) of a specific control by name.
    The raw_block can be passed modified to ac_set_control to update the control.
    """
    if object_type not in ("form", "report"):
        raise ValueError("ac_get_control only accepts object_type 'form' or 'report'")
    parsed = _get_parsed_controls(db_path, object_type, object_name)
    for c in parsed["controls"]:
        if c["name"].lower() == control_name.lower():
            return c
    names = [c["name"] for c in parsed["controls"]]
    raise ValueError(
        f"Control '{control_name}' not found in '{object_name}'. "
        f"Available controls: {names}"
    )


# ---------------------------------------------------------------------------
# _scan_control_properties — property-level scan of a SaveAsText export
# ---------------------------------------------------------------------------

_BEGIN_TYPED_RE = re.compile(r"^Begin\s+(\w+)\s*$")
_BEGIN_BARE_RE  = re.compile(r"^Begin\s*$")
_BEGIN_ANY_RE   = re.compile(r"^Begin\b")
_BEGIN_PROP_RE  = re.compile(r"^\w+\s*=\s*Begin\s*$")
_PROP_RE        = re.compile(r"^(\w+)\s*=(.*)")


def _skip_block(lines: list[str], i: int) -> int:
    """Return the index just past the `End` that closes the block opening at i."""
    depth = 0
    while i < len(lines):
        s = lines[i].rstrip("\r\n").strip()
        if _BEGIN_ANY_RE.match(s) or _BEGIN_PROP_RE.match(s):
            depth += 1
        elif s == "End":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return len(lines)


def _scan_control_properties(text: str,
                             properties: Optional[frozenset] = None) -> list[dict]:
    """Property-level scan of a form/report SaveAsText export.

    Returns ``[{control, control_type, property, value, line, scope}]`` with
    wrapped values already joined (see ``join_wrapped_value``) and ``line`` the
    1-based physical line where the assignment starts.

    ``properties=None`` means every property of the block; otherwise only the
    names in the set.

    Two details that a naive line scan gets wrong:
      - the block's ``Name =`` is not guaranteed to precede the property that
        cites it, so each block's name is resolved when the block CLOSES;
      - nested ``Prop = Begin`` blocks (ConditionalFormat, NameMap, GUID) carry
        their own properties and are skipped whole, same as ``_parse_controls``.

    Properties of the ``Begin Form`` / ``Begin Report`` block itself come back
    with ``control: ""`` and ``scope: "form"``. Blocks that are neither the
    form nor a known control type (sections, the defaults block) report
    nothing, and so do nameless control blocks — those are the defaults block's
    prototypes, not real controls.
    """
    ctrl_type_names = {v for v in CTRL_TYPE.values()}
    lines = text.splitlines()
    out: list[dict] = []
    stack: list[dict] = []

    def _flush(frame: dict) -> None:
        if not frame["pending"]:
            return
        if frame["scope"] == "control" and not frame["name"]:
            return
        for entry in frame["pending"]:
            entry["control"] = frame["name"] if frame["scope"] == "control" else ""
            entry["control_type"] = frame["token"]
            entry["scope"] = frame["scope"]
            out.append(entry)

    i = 0
    while i < len(lines):
        s = lines[i].rstrip("\r\n").strip()

        if _BEGIN_PROP_RE.match(s):
            i = _skip_block(lines, i)
            continue

        # Below the code-behind marker (or inside the legacy ClassModule block)
        # there is only VBA: no properties to read, and its `End`/assignment
        # lines would confuse the block tracking. Stop — the frames still on
        # the stack are flushed by the fallback after the loop.
        if s in ("CodeBehindForm", "CodeBehindReport"):
            break

        m_begin = _BEGIN_TYPED_RE.match(s)
        if m_begin:
            token = m_begin.group(1)
            if token.lower() == "classmodule":
                break
            if token in ("Form", "Report"):
                scope = "form"
            elif token in ctrl_type_names:
                scope = "control"
            else:
                scope = ""
            stack.append({"token": token, "scope": scope, "name": "", "pending": []})
            i += 1
            continue

        if _BEGIN_BARE_RE.match(s):
            stack.append({"token": "", "scope": "", "name": "", "pending": []})
            i += 1
            continue

        if s == "End":
            if stack:
                _flush(stack.pop())
            i += 1
            continue

        m_prop = _PROP_RE.match(s)
        if m_prop and stack:
            key = m_prop.group(1)
            value, last = join_wrapped_value(lines, i, m_prop.group(2))
            frame = stack[-1]
            if key == "Name" and not frame["name"]:
                frame["name"] = value
            if frame["scope"] and (properties is None or key in properties):
                frame["pending"].append(
                    {"property": key, "value": value, "line": i + 1}
                )
            i = last + 1
            continue

        i += 1

    while stack:       # unbalanced export — report what was collected anyway
        _flush(stack.pop())

    out.sort(key=lambda e: e["line"])
    return out


# ---------------------------------------------------------------------------
# ac_search_controls
# ---------------------------------------------------------------------------

def ac_search_controls(
    db_path: str, search_text: str, match_case: bool = False,
    max_results: int = 100, use_regex: bool = False,
    object_type: str = "all", properties: Optional[list[str]] = None,
) -> dict:
    """Search text/regex in the control (and form-level) properties of every
    form and/or report of the database.

    Returns {search_text, total_matches, results: [{object_type, object_name,
    control, control_type, property, value, line, scope}], truncated?}.
    """
    if object_type not in ("form", "report", "all"):
        raise ValueError("object_type must be 'form', 'report' or 'all'")

    from .code import ac_list_objects, ac_get_code
    from .constants import CONTROL_SEARCH_PROPS_EXTENDED
    from .vbe import _SEARCH_ERROR_CAP

    prop_filter: Optional[frozenset] = CONTROL_SEARCH_PROPS_EXTENDED
    if properties:
        if any(str(p).strip().lower() == "all" for p in properties):
            prop_filter = None          # every property of the block
        else:
            prop_filter = frozenset(properties)

    objects = ac_list_objects(db_path, "all")
    scan_types = ("form", "report") if object_type == "all" else (object_type,)

    results: list[dict] = []
    errors: list[dict] = []
    skipped = 0
    total = 0
    truncated = False

    for obj_type in scan_types:
        if truncated:
            break
        for obj_name in objects.get(obj_type, []):
            if truncated:
                break
            try:
                text = ac_get_code(db_path, obj_type, obj_name)
                entries = _scan_control_properties(text, prop_filter)
            except Exception as exc:
                # Never swallow this: a "0 matches" that hides an object we
                # could not read is a lie. Same contract as the other
                # multi-object scans.
                skipped += 1
                if len(errors) < _SEARCH_ERROR_CAP:
                    errors.append({
                        "object": f"{obj_type}:{obj_name}",
                        "error": str(exc).splitlines()[0] if str(exc) else repr(exc),
                    })
                continue
            for e in entries:
                if not text_matches(search_text, e["value"], match_case, use_regex):
                    continue
                results.append({
                    "object_type":  obj_type,
                    "object_name":  obj_name,
                    "control":      e["control"],
                    "control_type": e["control_type"],
                    "property":     e["property"],
                    "value":        e["value"],
                    "line":         e["line"],
                    "scope":        e["scope"],
                })
                total += 1
                if total >= max_results:
                    truncated = True
                    break

    out: dict = {
        "search_text": search_text,
        "total_matches": total,
        "results": results,
    }
    if truncated:
        out["truncated"] = True
    if skipped:
        out["objects_skipped"] = skipped
        out["errors"] = errors
        out["warning"] = (
            f"{skipped} object(s) could not be exported — results may be "
            "incomplete."
        )
    return out


# ---------------------------------------------------------------------------
# Section / control type resolution
# ---------------------------------------------------------------------------

def _resolve_section(section_val) -> int:
    """Accepts number (0) or name ('detail', 'header', 'reportheader', etc.)."""
    if isinstance(section_val, str):
        key = section_val.lower().replace(" ", "").replace("_", "")
        if key in SECTION_MAP:
            return SECTION_MAP[key]
        try:
            return int(key)
        except ValueError:
            valid = sorted(set(SECTION_MAP.keys()))
            raise ValueError(
                f"Section '{section_val}' not recognized. "
                f"Valid: {valid} or number (0-24)"
            )
    return int(coerce_prop(section_val))


def _resolve_ctrl_type(ctrl_type) -> int:
    """Accepts name ('CommandButton') or number (104)."""
    if isinstance(ctrl_type, int):
        return ctrl_type
    try:
        return int(ctrl_type)
    except (ValueError, TypeError):
        key = str(ctrl_type).lower()
        if key in CTRL_TYPE_BY_NAME:
            return CTRL_TYPE_BY_NAME[key]
        raise ValueError(
            f"Unknown control type: '{ctrl_type}'. "
            f"Use a number or one of: {list(CTRL_TYPE.values())}"
        )


# ---------------------------------------------------------------------------
# Design-view helpers
# ---------------------------------------------------------------------------

def _open_in_design(app: Any, object_type: str, object_name: str) -> None:
    """Opens a form/report in Design view."""
    try:
        if object_type == "form":
            app.DoCmd.OpenForm(object_name, AC_DESIGN)
        else:
            app.DoCmd.OpenReport(object_name, AC_DESIGN)
    except Exception as exc:
        raise RuntimeError(
            f"Could not open '{object_name}' in Design view. "
            f"If it is open in Normal view, close it first.\nError: {exc}"
        )


def _save_and_close(app: Any, object_type: str, object_name: str) -> None:
    """Saves and closes a form/report open in Design view."""
    ac_type = AC_FORM if object_type == "form" else AC_REPORT
    try:
        app.DoCmd.Close(ac_type, object_name, AC_SAVE_YES)
    except Exception as exc:
        log.warning("Error closing '%s': %s", object_name, exc)


def _get_design_obj(app: Any, object_type: str, object_name: str) -> Any:
    """Returns the Form or Report object open in Design view."""
    return app.Forms(object_name) if object_type == "form" else app.Reports(object_name)


# ---------------------------------------------------------------------------
# ac_create_control
# ---------------------------------------------------------------------------

def ac_create_control(
    db_path: str, object_type: str, object_name: str,
    control_type: Any, props: dict, class_name: Optional[str] = None,
    control_name: Optional[str] = None, skip_lint: bool = False,
    snap_to_grid: bool = False, full_lint: bool = False,
) -> dict:
    """
    Creates a new control in a form/report by opening it in Design view.
    control_type: name ('CommandButton') or number (104).

    props: dict of properties. Special keys passed to CreateControl:
      section (default 0=Detail), parent (''), column_name (''),
      left, top, width, height (twips; -1 = automatic).
    All special keys are matched case-insensitively, so ``Parent``, ``parent``,
    ``Left`` and ``left`` are all extracted as positional CreateControl args
    instead of being attempted as COM properties (where ``Parent`` would fail
    with "Property 'CreateControl.Parent' can not be set").
    The rest are assigned as COM properties on the created control. Properties
    that raise via setattr() fall back to ``ctrl.Properties(key).Value = val``
    before being recorded in ``property_errors`` — this rescues a few props
    Access exposes only via the Properties collection.

    ``control_name`` is an optional top-level convenience: if provided, it is
    applied as the control Name *after* CreateControl, replacing the auto-
    generated ``Command1`` / ``Label2`` / ``TextBox3`` etc. Without this, you
    had to pass ``"Name": "myBtn"`` inside ``props`` (still supported and
    takes precedence if both are present).

    For ActiveX controls (type 119 = acCustomControl), pass class_name with the ProgID
    of the control (e.g.: 'Shell.Explorer.2', 'MSCAL.Calendar.7') to initialize the OLE.

    For WebBrowser, use type 128 (acWebBrowser) instead of 119 — creates a native
    WebBrowser control without needing ActiveX.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")

    app = _Session.connect(db_path)
    ctype = _resolve_ctrl_type(control_type)

    # Extract positional/structural params from props (case-insensitive).
    # Without this, e.g. {"Parent": "pagGeneral"} would be passed to
    # setattr(ctrl, "Parent", ...) which Access rejects with
    # "Property 'CreateControl.Parent' can not be set" — even though Parent
    # is the 4th positional arg of CreateControl().
    props = dict(props)  # copia para no mutar el original
    section     = _resolve_section(_pop_ci(props, "section",     0))
    parent      = str(_pop_ci(props, "parent",      ""))
    column_name = str(_pop_ci(props, "column_name", ""))
    left        = _coord(_pop_ci(props, "left",   -1))
    top         = _coord(_pop_ci(props, "top",    -1))
    width       = _coord(_pop_ci(props, "width",  -1))
    height      = _coord(_pop_ci(props, "height", -1))

    # Opt-in: round positional dimensions to the design grid (60 twips). A
    # value of -1 means "let Access decide" — leave those untouched.
    if snap_to_grid:
        left   = left   if left   < 0 else _snap_grid(left)
        top    = top    if top    < 0 else _snap_grid(top)
        width  = width  if width  < 0 else _snap_grid(width)
        height = height if height < 0 else _snap_grid(height)

    # Top-level control_name → props['Name'] (only if not already explicit).
    if control_name and not any(k.lower() == "name" for k in props):
        props["Name"] = control_name

    _open_in_design(app, object_type, object_name)
    try:
        try:
            if object_type == "form":
                ctrl = app.CreateControl(
                    object_name, ctype, section, parent, column_name,
                    left, top, width, height,
                )
            else:
                ctrl = app.CreateReportControl(
                    object_name, ctype, section, parent, column_name,
                    left, top, width, height,
                )
        except Exception as exc:
            section_names = [k for k, v in SECTION_MAP.items() if v == section]
            raise RuntimeError(
                f"Error creating control in section={section} "
                f"({', '.join(section_names) or 'unknown'}): {exc}. "
                f"Verify that the section exists in the {object_type}. "
                f"Valid sections: 0=Detail, 1=Header, 2=Footer, "
                f"3=PageHeader, 4=PageFooter"
            )

        # ActiveX: set ProgID via Class property to initialize OLE
        if class_name and ctype == 119:  # acCustomControl
            try:
                ctrl.Class = class_name
            except Exception as exc:
                log.warning("Could not set Class='%s': %s", class_name, exc)

        # Apply Name first so subsequent prop failures reference the new name.
        name_val = None
        for k in list(props):
            if k.lower() == "name":
                name_val = props.pop(k)
                break
        if name_val is not None:
            try:
                ctrl.Name = str(name_val)
            except Exception as exc:
                log.warning("Could not rename new control to '%s': %s", name_val, exc)

        errors: dict[str, str] = {}
        for key, val in props.items():
            cv = coerce_named_prop(key, val)
            try:
                setattr(ctrl, key, cv)
                continue
            except Exception as exc_attr:
                # Fallback via Properties collection — rescues some props
                # Access exposes only there (e.g. ScrollBars on some controls).
                try:
                    ctrl.Properties(key).Value = cv
                    continue
                except Exception:
                    errors[key] = str(exc_attr)

        result: dict = {
            "name":         ctrl.Name,
            "control_type": ctype,
            "type_name":    COM_CTRL_TYPE.get(ctype, f"Type{ctype}"),
        }
        if errors:
            result["property_errors"] = errors
    finally:
        _save_and_close(app, object_type, object_name)
        # Invalidate caches — form changed in Design view
        invalidate_object_caches(object_type, object_name)

    if not parent:
        _attach_tab_hint(result, db_path, object_type, object_name, skip_lint)
    return _attach_lint(result, db_path, object_type, object_name, skip_lint,
                        focus_controls={result["name"]}, full_lint=full_lint)


def _attach_tab_hint(result: dict, db_path: str, object_type: str,
                     object_name: str, skip_lint: bool) -> None:
    """Warn if the control just created landed inside a tab control unparented.

    Only called when `parent` was empty — with a parent there is nothing to warn
    about. Shares the `skip_lint` switch (one "do no extra work" flag) and costs
    nothing on top of it: _build_model reads the same cached export the lint does.

    Never raises: like _attach_lint, a failure here must not break the mutation.
    """
    if skip_lint or object_type not in ("form", "report"):
        return
    try:
        from .lint import _build_model, tab_parent_hint
        hint = tab_parent_hint(
            _build_model(db_path, object_type, object_name), result["name"])
        if hint:
            result["warning"] = hint
    except Exception:
        pass


def _attach_lint(result: dict, db_path: str, object_type: str,
                 object_name: str, skip_lint: bool,
                 focus_controls: Optional[set] = None,
                 full_lint: bool = False) -> dict:
    """Attach a compact deterministic lint of the affected object to a design
    mutation's result. Deterministic and unconditional (unless skip_lint) so a
    broken layout surfaces on every edit — the LLM cannot wave it through.

    By default the violations are scoped to the controls this mutation touched
    (focus_controls), so pre-existing issues on unrelated controls of a big
    inherited form don't bury the result; the error/warning/info counts stay
    whole-form. full_lint=True keeps the unfiltered violations list.

    Never raises: lint failures leave the mutation result untouched.
    """
    if skip_lint or object_type not in ("form", "report"):
        return result
    try:
        from .lint import lint_compact
        compact = lint_compact(
            db_path, object_type, object_name,
            focus_controls=None if full_lint else focus_controls,
        )
        if compact is not None:
            result["lint"] = compact
    except Exception:
        pass
    return result


def _coord(val: Any) -> int:
    """Coerce a CreateControl geometry argument to int twips (-1 = automatic).

    NOT coerce_prop: that one maps the *string* "-1" to True (in Access -1 IS
    True, and boolean properties depend on it), and int(True) is 1. Since some
    MCP clients serialise every argument as a string, asking for the automatic
    position with "-1" used to place the control at 1 twip instead.
    """
    if isinstance(val, bool):
        return -1 if val else 0
    try:
        return int(val)
    except (TypeError, ValueError):
        try:
            return int(float(str(val).strip()))
        except (TypeError, ValueError):
            return -1


def _pop_ci(d: dict, key: str, default: Any) -> Any:
    """Pop `key` from dict d, matching keys case-insensitively.

    Returns `default` if no key matches. Removes ONLY the first match so a
    caller passing both ``parent`` and ``Parent`` (silly but possible) still
    sees an error from the loop below — we don't silently swallow dupes.
    """
    for k in list(d):
        if k.lower() == key.lower():
            return d.pop(k)
    return default


# ---------------------------------------------------------------------------
# ac_delete_control
# ---------------------------------------------------------------------------

def ac_delete_control(
    db_path: str, object_type: str, object_name: str, control_name: str
) -> str:
    """Deletes a control from a form/report by opening it in Design view."""
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    try:
        if object_type == "form":
            app.DeleteControl(object_name, control_name)
        else:
            app.DeleteReportControl(object_name, control_name)
    finally:
        _save_and_close(app, object_type, object_name)
        # Invalidate caches — form changed in Design view
        invalidate_object_caches(object_type, object_name)

    return f"OK: control '{control_name}' deleted from '{object_name}'"


# ---------------------------------------------------------------------------
# ac_export_text / ac_import_text
# ---------------------------------------------------------------------------

def ac_export_text(db_path: str, object_type: str, object_name: str,
                   output_path: str) -> dict:
    """Exports a form/report/module/query/macro as text via SaveAsText.

    Does NOT open the object in Design view — does not recalculate positions.
    The resulting file is UTF-16 LE with BOM.
    """
    if object_type not in ("form", "report", "module", "query", "macro"):
        raise ValueError("object_type must be form, report, module, query or macro")
    app = _Session.connect(db_path)
    app.SaveAsText(AC_TYPE[object_type], object_name, output_path)
    file_size = os.path.getsize(output_path)
    return {"path": output_path, "file_size": file_size,
            "object": object_name, "type": object_type}


# _split_code_behind has moved to helpers.split_code_behind — it was
# duplicated byte-for-byte in code.py and controls.py.
from .helpers import split_code_behind as _split_code_behind  # noqa: E402,F401


def _inject_vba_after_import(app: Any, object_type: str, name: str, vba_code: str) -> None:
    """
    Injects VBA code into a form/report after importing it.
    Activates HasModule by opening in Design view, then uses VBE to insert the code.
    """
    if not vba_code.strip():
        return

    # 1. Open in Design view and activate HasModule
    _open_in_design(app, object_type, name)
    try:
        obj = _get_design_obj(app, object_type, name)
        obj.HasModule = True
    finally:
        _save_and_close(app, object_type, name)

    # 2. Clear VBE cache (module was just created)
    cache_key = f"{object_type}:{name}"
    _Session._cm_cache.pop(cache_key, None)

    # 3. Inject code via VBE (lazy import to avoid circular)
    from .vbe import _get_code_module, _save_vbe_module
    cm = _get_code_module(app, object_type, name)
    total = cm.CountOfLines

    # Delete auto-generated content by Access (Option Compare Database, etc.)
    # to avoid duplicates with the VBA we are about to inject
    if total > 0:
        cm.DeleteLines(1, total)

    # Normalize line endings to \r\n (VBE requires it)
    vba_code = vba_code.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    if not vba_code.endswith("\r\n"):
        vba_code += "\r\n"

    # Ensure Option Compare Database and Option Explicit at the top
    vba_lines = vba_code.split("\r\n")
    has_compare = any(re.match(r'^\s*Option\s+Compare', l, re.I) for l in vba_lines[:5])
    has_explicit = any(re.match(r'^\s*Option\s+Explicit', l, re.I) for l in vba_lines[:5])
    prepend = []
    if not has_compare:
        prepend.append("Option Compare Database")
    if not has_explicit:
        prepend.append("Option Explicit")
    if prepend:
        vba_code = "\r\n".join(prepend) + "\r\n" + vba_code

    cm.InsertLines(1, vba_code)
    # Without this, closing the database drops the code without any error.
    _save_vbe_module(app, AC_TYPE[object_type], name)

    # Invalidate caches
    _Session._cm_cache.pop(cache_key, None)


def ac_import_text(db_path: str, object_type: str, object_name: str,
                   input_path: str) -> dict:
    """Imports a form/report/module/query/macro from text via LoadFromText.

    REPLACES the object if it already exists (deletes it first).
    Does NOT open in Design view — does not recalculate control positions.
    The file must be UTF-16 LE with BOM (the SaveAsText format).

    For forms/reports with CodeBehindForm section: automatically splits the VBA
    and injects via VBE (same as access_set_code) to avoid encoding errors.
    """
    if object_type not in ("form", "report", "module", "query", "macro"):
        raise ValueError("object_type must be form, report, module, query or macro")
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"File not found: {input_path}")

    # For forms/reports: read the content and detect CodeBehindForm
    if object_type in ("form", "report"):
        content, _enc = read_tmp(input_path)
        if "CodeBehindForm" in content or "CodeBehindReport" in content:
            log.info("ac_import_text: detectado CodeBehindForm en '%s', usando VBA split", object_name)
            # Split VBA from form text (avoids encoding errors in LoadFromText)
            form_code, vba_code = _split_code_behind(content)
            if vba_code:
                form_code = re.sub(r"^\s*HasModule\s*=.*$", "", form_code, flags=re.MULTILINE)

            app = _Session.connect(db_path)
            try:
                app.DoCmd.Close(AC_TYPE[object_type], object_name, AC_SAVE_NO)
            except Exception:
                pass
            try:
                app.DoCmd.DeleteObject(AC_TYPE[object_type], object_name)
            except Exception:
                pass

            fd, tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_imp_")
            os.close(fd)
            try:
                write_tmp(tmp, form_code, encoding="utf-16")
                try:
                    app.LoadFromText(AC_TYPE[object_type], object_name, tmp)
                except Exception as e:
                    raise RuntimeError(
                        f"LoadFromText failed for '{object_name}': {e}\n"
                        f"Check the form text syntax (without VBA). "
                        f"Use access_set_code for more error details."
                    ) from e
            finally:
                try:
                    os.unlink(tmp)
                except OSError:
                    pass

            if vba_code:
                _inject_vba_after_import(app, object_type, object_name, vba_code)

            invalidate_object_caches(object_type, object_name)
            return {"status": "imported", "object": object_name, "type": object_type,
                    "source": input_path, "vba_injected": bool(vba_code)}

    app = _Session.connect(db_path)
    # Close if open and delete existing
    try:
        app.DoCmd.Close(AC_TYPE[object_type], object_name, AC_SAVE_NO)
    except Exception:
        pass
    try:
        app.DoCmd.DeleteObject(AC_TYPE[object_type], object_name)
    except Exception:
        pass
    # Import from text
    try:
        app.LoadFromText(AC_TYPE[object_type], object_name, input_path)
    except Exception as e:
        raise RuntimeError(
            f"LoadFromText failed for '{object_name}': {e}\n"
            f"For forms/reports with VBA: use access_set_code instead of access_import_text."
        ) from e
    # Invalidate caches
    invalidate_object_caches(object_type, object_name)
    return {"status": "imported", "object": object_name, "type": object_type,
            "source": input_path}


# ---------------------------------------------------------------------------
# ac_set_control_props
# ---------------------------------------------------------------------------

def ac_set_control_props(
    db_path: str, object_type: str, object_name: str,
    control_name: str, props: dict, skip_lint: bool = False,
    snap_to_grid: bool = False, full_lint: bool = False,
) -> dict:
    """
    Modifies properties of an existing control by opening the form/report in Design view.
    props: dict {property: value}. Values are automatically converted
    to int/bool when appropriate.
    With ``snap_to_grid``, any Left/Top/Width/Height in props is rounded to the
    60-twip design grid before being applied.
    Returns {"applied": [...], "errors": {...}}.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")

    if snap_to_grid:
        props = dict(props)
        for k in list(props):
            if k.lower() in ("left", "top", "width", "height"):
                v = _coord(props[k])   # not coerce_prop -- see _coord's docstring
                if v >= 0:
                    props[k] = _snap_grid(v)

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    applied: list[str] = []
    errors: dict[str, str] = {}
    try:
        obj  = _get_design_obj(app, object_type, object_name)
        ctrl = obj.Controls(control_name)
        for key, val in props.items():
            try:
                setattr(ctrl, key, coerce_named_prop(key, val))
                applied.append(key)
            except Exception as exc:
                errors[key] = str(exc)
    finally:
        _save_and_close(app, object_type, object_name)
        # Invalidate caches — form changed in Design view
        invalidate_object_caches(object_type, object_name)

    return _attach_lint({"applied": applied, "errors": errors},
                        db_path, object_type, object_name, skip_lint,
                        focus_controls={control_name}, full_lint=full_lint)


# ---------------------------------------------------------------------------
# ac_set_form_property / ac_get_form_property
# ---------------------------------------------------------------------------

def _get_indexed(obj: Any, prop: str, index: int) -> Any:
    """
    Returns obj.prop(index) for the parameterized properties of a form/report
    (Section, GroupLevel).  pywin32's late binding cannot call them
    (`obj.Section(0)` raises -2147352573 "member not found"), so they are
    invoked through the raw IDispatch.
    """
    import pythoncom
    import win32com.client

    raw = obj._oleobj_.Invoke(
        obj._oleobj_.GetIDsOfNames(0, prop), 0,
        pythoncom.DISPATCH_PROPERTYGET | pythoncom.DISPATCH_METHOD, True, index)
    return win32com.client.Dispatch(raw)


def _get_section_obj(obj: Any, section) -> Any:
    """
    Returns Form/Report.Section(n).  The named accessors are no substitute:
    `ReportHeader` does not resolve on a report.
    """
    import pythoncom

    index = _resolve_section(section)
    try:
        return _get_indexed(obj, "Section", index)
    except pythoncom.com_error as exc:
        raise ValueError(
            f"Section {section!r} (index {index}) does not exist on this "
            f"form/report. Header/footer and group sections exist only once "
            f"they are enabled. Access said: {exc}"
        ) from None


def _has_section(obj: Any, section) -> bool:
    """True if the form/report has this section (number or name)."""
    try:
        _get_section_obj(obj, section)
        return True
    except ValueError:
        return False


def ac_set_form_property(
    db_path: str, object_type: str, object_name: str, props: dict,
    section=None,
) -> dict:
    """
    Sets properties at the form/report level by opening in Design view.
    Useful for changing RecordSource, Caption, DefaultView, HasModule, etc.
    With ``section`` (number or name, e.g. 0 / "Detail" / "FormHeader") the
    properties go to that section instead (BackColor, Height, Visible...).
    props: dict {property: value}. Values are automatically converted to int/bool.
    Returns {"applied": [...], "errors": {...}}.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    applied: list[str] = []
    errors: dict[str, str] = {}
    try:
        obj = _get_design_obj(app, object_type, object_name)
        if section is not None:
            obj = _get_section_obj(obj, section)
        for key, val in props.items():
            try:
                setattr(obj, key, coerce_named_prop(key, val))
                applied.append(key)
            except Exception as exc:
                errors[key] = str(exc)
    finally:
        _save_and_close(app, object_type, object_name)
        # Invalidate caches — form properties changed
        invalidate_object_caches(object_type, object_name)

    return {"applied": applied, "errors": errors}


def ac_get_form_property(
    db_path: str, object_type: str, object_name: str,
    property_names: list[str] | None = None,
    section=None,
) -> dict:
    """
    Reads properties of a form/report by opening it in Design view, or of one
    of its sections when ``section`` is given (number or name).
    If property_names is None, reads all readable properties.
    Returns {"object": str, "type": str, "properties": {...}}.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    properties: dict = {}
    errors: dict[str, str] = {}
    try:
        obj = _get_design_obj(app, object_type, object_name)
        if section is not None:
            obj = _get_section_obj(obj, section)
        if property_names:
            for pname in property_names:
                try:
                    properties[pname] = serialize_value(obj.Properties(pname).Value)
                except Exception as exc:
                    errors[pname] = str(exc)
        else:
            # Read all readable properties
            for i in range(obj.Properties.Count):
                try:
                    p = obj.Properties(i)
                    properties[p.Name] = serialize_value(p.Value)
                except Exception:
                    pass  # Skip unreadable properties
    finally:
        _save_and_close(app, object_type, object_name)

    result: dict = {
        "object": object_name,
        "type": object_type,
        "properties": properties,
    }
    if section is not None:
        result["section"] = section
    if errors:
        result["errors"] = errors
    return result


# ---------------------------------------------------------------------------
# ac_set_multiple_controls
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# ac_manage_tab_order — read / set / auto_renumber TabIndex on a form/report
# ---------------------------------------------------------------------------

# Section name lookup: section value (0..8) -> friendly name
_SECTION_NAME = {
    0: "Detail",
    1: "FormHeader",
    2: "FormFooter",
    3: "PageHeader",
    4: "PageFooter",
    5: "GroupLevel1Header",
    6: "GroupLevel1Footer",
    7: "GroupLevel2Header",
    8: "GroupLevel2Footer",
}

# Control types that DO NOT support TabIndex.  Mirrors CTRL_TYPE numbers from
# .constants: 100=Label, 101=Rectangle, 102=Line, 103=Image, 114=PageBreak.
# Page (118) is excluded too — TabIndex on a Page is meaningless; tab pages are
# navigated via the parent TabControl.
_NON_TABBABLE_TYPES = frozenset({100, 101, 102, 103, 114, 118})


def _ctrl_section(ctrl: Any) -> Optional[int]:
    """Return Section value (0..8) for a control, or None if not exposed."""
    try:
        return int(ctrl.Section)
    except Exception:
        return None


def ac_manage_tab_order(
    db_path: str,
    object_type: str,
    object_name: str,
    action: str,
    tab_order: Optional[list[str]] = None,
    section: Optional[str] = None,
) -> dict:
    """Read / set / auto-renumber control TabIndex on a form or report.

    Actions:
      - get: returns {section_name: [{name, tab_index, tab_stop, control_type}]}
        ordered by TabIndex within each section.
      - set: assigns TabIndex 0..N-1 in the order of `tab_order` (list of
        control names). Existing TabStop is preserved.
      - auto_renumber: reads current order by TabIndex and reassigns to a
        contiguous 0..N-1 sequence per section. Useful after deleting controls.

    If `section` is provided (e.g. 'Detail', 'FormHeader'), the operation is
    restricted to controls in that section.

    Controls that don't support TabIndex (Label, Line, Rectangle, Image,
    PageBreak, Page) are skipped silently.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")
    if action not in ("get", "set", "auto_renumber"):
        raise ValueError(
            f"action must be one of get/set/auto_renumber, got: {action!r}"
        )
    if action == "set":
        if not tab_order or not isinstance(tab_order, list):
            raise ValueError(
                "action='set' requires `tab_order` (list of control names)"
            )

    # Normalise the section filter to its int value for fast comparison
    section_filter: Optional[int] = None
    if section:
        key = str(section).lower().replace(" ", "").replace("_", "")
        if key in SECTION_MAP:
            section_filter = SECTION_MAP[key]
        else:
            try:
                section_filter = int(key)
            except ValueError:
                raise ValueError(
                    f"Unknown section '{section}'. "
                    f"Valid names: {sorted(set(SECTION_MAP.keys()))}"
                )

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    try:
        obj = _get_design_obj(app, object_type, object_name)

        # Gather tabbable controls
        # Each entry: (ctrl_com, name, ctrl_type, section_int, current_tab_index, tab_stop)
        ctrls: list[tuple] = []
        for i in range(obj.Controls.Count):
            try:
                c = obj.Controls(i)
            except Exception:
                continue
            try:
                ctype = int(c.ControlType)
            except Exception:
                ctype = -1
            if ctype in _NON_TABBABLE_TYPES:
                continue
            sec = _ctrl_section(c)
            if section_filter is not None and sec != section_filter:
                continue
            # Probe TabIndex — if the control truly doesn't expose it, skip
            try:
                cur_idx = int(c.TabIndex)
            except Exception:
                continue
            try:
                tab_stop = bool(c.TabStop)
            except Exception:
                tab_stop = True
            try:
                cname = c.Name
            except Exception:
                continue
            ctrls.append((c, cname, ctype, sec if sec is not None else -1,
                          cur_idx, tab_stop))

        if action == "get":
            # Group by section, sort by TabIndex
            grouped: dict[str, list[dict]] = {}
            for _c, name, ctype, sec, idx, tstop in ctrls:
                sec_name = _SECTION_NAME.get(sec, f"Section{sec}")
                grouped.setdefault(sec_name, []).append({
                    "name": name,
                    "tab_index": idx,
                    "tab_stop": tstop,
                    "control_type": ctype,
                    "type_name": COM_CTRL_TYPE.get(ctype, f"Type{ctype}"),
                })
            for sec_name in grouped:
                grouped[sec_name].sort(key=lambda d: d["tab_index"])
            return {
                "object_type": object_type,
                "object_name": object_name,
                "action": "get",
                "section_filter": section,
                "total_controls": sum(len(v) for v in grouped.values()),
                "sections": grouped,
            }

        elif action == "set":
            # Validate all names exist among the gathered tabbable controls
            ctrl_by_name = {name.lower(): tup for tup in ctrls for name in (tup[1],)}
            missing = [n for n in tab_order if n.lower() not in ctrl_by_name]
            if missing:
                available = sorted(t[1] for t in ctrls)
                raise ValueError(
                    f"Unknown control(s) in tab_order: {missing}. "
                    f"Available tabbable controls: {available}"
                )

            # Access enforces TabIndex to be in the range 0..(N-1) within a
            # section AND unique. When you assign a TabIndex to a control,
            # Access automatically renumbers the other controls in that
            # section to preserve uniqueness — this is documented and is the
            # idiomatic way to reorder. So we just set the target index in
            # the requested order; Access handles the cascading internally.
            applied: list[dict] = []
            for new_idx, ctrl_name in enumerate(tab_order):
                tup = ctrl_by_name[ctrl_name.lower()]
                ctrl_com = tup[0]
                try:
                    ctrl_com.TabIndex = new_idx
                    applied.append({"name": ctrl_name, "tab_index": new_idx})
                except Exception as exc:
                    raise RuntimeError(
                        f"Could not set TabIndex={new_idx} on '{ctrl_name}': {exc}"
                    )

            return {
                "object_type": object_type,
                "object_name": object_name,
                "action": "set",
                "section_filter": section,
                "applied": applied,
                "count": len(applied),
            }

        else:  # auto_renumber
            # Group by section, sort by current TabIndex, reassign 0..N-1.
            # Same idiom as 'set' — single-pass, in target order; Access
            # auto-renumbers the rest to preserve uniqueness.
            by_section: dict[int, list[tuple]] = {}
            for tup in ctrls:
                by_section.setdefault(tup[3], []).append(tup)
            applied_per_section: dict[str, list[dict]] = {}
            for sec, lst in by_section.items():
                lst.sort(key=lambda t: t[4])  # stable sort by current index
                sec_name = _SECTION_NAME.get(sec, f"Section{sec}")
                done: list[dict] = []
                for new_idx, tup in enumerate(lst):
                    try:
                        tup[0].TabIndex = new_idx
                        done.append({"name": tup[1], "tab_index": new_idx})
                    except Exception as exc:
                        log.warning(
                            "auto_renumber: failed on '%s' (%s)", tup[1], exc
                        )
                applied_per_section[sec_name] = done

            return {
                "object_type": object_type,
                "object_name": object_name,
                "action": "auto_renumber",
                "section_filter": section,
                "sections": applied_per_section,
                "count": sum(len(v) for v in applied_per_section.values()),
            }
    finally:
        _save_and_close(app, object_type, object_name)
        invalidate_object_caches(object_type, object_name)


def ac_set_multiple_controls(
    db_path: str, object_type: str, object_name: str,
    controls: list[dict], skip_lint: bool = False,
    full_lint: bool = False,
) -> dict:
    """
    Modifies properties of multiple controls in a single operation.
    Opens the form/report in Design view only once.
    controls: [{"name": str, "props": {prop: val, ...}}, ...]
    Returns {"results": [{"name": str, "applied": [...], "errors": {...}}, ...]}.
    """
    if object_type not in ("form", "report"):
        raise ValueError("Only 'form' or 'report'")
    if not controls:
        return {"error": "No controls provided."}

    app = _Session.connect(db_path)
    _open_in_design(app, object_type, object_name)
    results: list[dict] = []
    try:
        obj = _get_design_obj(app, object_type, object_name)
        for ctrl_spec in controls:
            ctrl_name = ctrl_spec["name"]
            ctrl_props = ctrl_spec.get("props", {})
            applied: list[str] = []
            errors: dict[str, str] = {}
            try:
                ctrl = obj.Controls(ctrl_name)
                for key, val in ctrl_props.items():
                    try:
                        setattr(ctrl, key, coerce_named_prop(key, val))
                        applied.append(key)
                    except Exception as exc:
                        errors[key] = str(exc)
            except Exception as exc:
                errors["_control"] = f"Control '{ctrl_name}' not found: {exc}"
            entry: dict = {"name": ctrl_name, "applied": applied}
            if errors:
                entry["errors"] = errors
            results.append(entry)
    finally:
        _save_and_close(app, object_type, object_name)
        invalidate_object_caches(object_type, object_name)

    focus = {c.get("name") for c in controls if c.get("name")}
    return _attach_lint({"results": results},
                        db_path, object_type, object_name, skip_lint,
                        focus_controls=focus, full_lint=full_lint)
