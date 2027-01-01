"""
Object management: list, get, set, delete objects, create form, export structure.
"""

import os
import re
import tempfile
import threading
from pathlib import Path
from typing import Any

from .core import (
    AC_TYPE, _Session, _parsed_controls_cache, log,
    invalidate_all_caches, invalidate_object_caches,
)
from .constants import BINARY_SECTIONS, AC_FORM, AC_SAVE_NO
from .helpers import read_tmp, write_tmp, strip_binary_sections, restore_binary_sections


# ---------------------------------------------------------------------------
# Design-view helpers (used by _inject_vba_after_import)
# ---------------------------------------------------------------------------
# These are small private helpers also used by controls module.  Duplicated
# here to keep the module self-contained; the canonical copy lives in helpers
# once that module is extended.

_AC_DESIGN   = 1   # acDesign / acViewDesign
_AC_SAVE_YES = 1   # acSaveYes
_AC_REPORT   = 3   # acReport


# ---------------------------------------------------------------------------
# Heuristics: distinguish a full form/report text export from raw VBA code
# ---------------------------------------------------------------------------

# A form/report text export ALWAYS starts (after optional BOM/whitespace) with
# `Version =NN` on the FIRST non-blank line, followed by `VersionRequired`,
# `Checksum`, `Begin Form`/`Begin Report`, etc. We anchor to the head of the
# file to avoid false positives from VBA comments that mention "Begin Form"
# or strings containing "Version =".
#
# Heuristic order:
#   1. Strip BOM and leading whitespace/blank lines.
#   2. If the first non-blank line matches `Version =NN` → form export.
#   3. Else, if `Option Compare` / `Option Explicit` / Sub/Function/etc.
#      appears in the first ~20 lines → VBA-only.
#   4. Else → treat as form export (legacy behaviour) to be safe — strict
#      callers can prepend `Option Compare Database` to force VBE injection.
_FIRST_LINE_VERSION_RE = re.compile(
    r"^Version\s*=\s*\d+",
    re.IGNORECASE,
)
_VBA_HINT_RE = re.compile(
    r"^\s*(Option\s+(Compare|Explicit|Base|Private)\b|"
    r"(Public|Private|Friend)?\s*(Static\s+)?(Sub|Function|Property|Const|Dim|Type|Enum)\b)",
    re.IGNORECASE | re.MULTILINE,
)


def _looks_like_vba_only(code: str) -> bool:
    """True when `code` is plain VBA (no form/report definition).

    Used by ac_set_code to take the VBE-injection shortcut for existing
    forms/reports instead of round-tripping through LoadFromText. The
    detector anchors to the head of the file (first non-blank line) so a
    VBA comment like ``' Begin Form: this proc opens ...`` does NOT
    classify the code as a form export by mistake.

    Returns False on empty/whitespace-only input so the legacy
    LoadFromText path stays out of the way for the no-op case.
    """
    if not code or not code.strip():
        return False
    # Strip BOM and find first non-blank line
    head = code.lstrip("﻿").lstrip()
    first_line = head.split("\n", 1)[0].strip()
    if _FIRST_LINE_VERSION_RE.match(first_line):
        # Genuine form/report text export — let LoadFromText handle it.
        return False
    # Probe the first 20 lines for VBA hints. We bound the search so a stray
    # `Option` deep inside a multi-thousand-line form text export doesn't
    # accidentally re-route to VBE injection.
    head_lines = "\n".join(head.split("\n")[:20])
    return bool(_VBA_HINT_RE.search(head_lines))


def _open_in_design(app: Any, object_type: str, object_name: str) -> None:
    """Opens a form/report in Design view."""
    try:
        if object_type == "form":
            app.DoCmd.OpenForm(object_name, _AC_DESIGN)
        else:
            app.DoCmd.OpenReport(object_name, _AC_DESIGN)
    except Exception as exc:
        raise RuntimeError(
            f"Could not open '{object_name}' in Design view. "
            f"If it is open in Normal view, close it first.\nError: {exc}"
        )


def _save_and_close(app: Any, object_type: str, object_name: str) -> None:
    """Saves and closes a form/report open in Design view."""
    ac_type = AC_FORM if object_type == "form" else _AC_REPORT
    try:
        app.DoCmd.Close(ac_type, object_name, _AC_SAVE_YES)
    except Exception as exc:
        log.warning("Error closing '%s': %s", object_name, exc)


def _get_design_obj(app: Any, object_type: str, object_name: str) -> Any:
    """Returns the Form or Report object open in Design view."""
    return app.Forms(object_name) if object_type == "form" else app.Reports(object_name)


# ---------------------------------------------------------------------------
# List objects
# ---------------------------------------------------------------------------

def ac_list_objects(db_path: str, object_type: str = "all") -> dict:
    """Returns a dict {type: [names...]} with the database objects."""
    app = _Session.connect(db_path)

    # CurrentData  -> data objects (tables, queries)
    # CurrentProject -> code objects (forms, reports, modules, macros)
    containers = {
        "table":  app.CurrentData.AllTables,
        "query":  app.CurrentData.AllQueries,
        "form":   app.CurrentProject.AllForms,
        "report": app.CurrentProject.AllReports,
        "macro":  app.CurrentProject.AllMacros,
        "module": app.CurrentProject.AllModules,
    }

    keys = list(containers) if object_type == "all" else [object_type]
    result: dict[str, list] = {}

    for k in keys:
        if k not in containers:
            continue
        col = containers[k]
        names = [col.Item(i).Name for i in range(col.Count)]
        if k == "table":
            # Filter out system and temp tables
            names = [n for n in names if not n.startswith("MSys") and not n.startswith("~")]
        result[k] = names

    return result


# ---------------------------------------------------------------------------
# Delete object
# ---------------------------------------------------------------------------

# Grace before the _save_all_modules watchdog starts dismissing dialogs.  A
# working RunCommand(280) returns in milliseconds; anything still blocked after
# this is the modal we are here for.
_SAVE_MODULES_GRACE = 1.5


def _save_all_modules(app) -> None:
    """Best-effort: persist dirty VBA modules so DoCmd.DeleteObject does not
    pop 'Do you want to save changes to the design of module X?' (issue #31 —
    the dirty state can come from user code run via eval, e.g. a
    VBComponents.Add, so per-tool bookkeeping is not enough).

    acCmdSaveAllModules = 280 (AcCommand).  Saves without compiling, unlike
    acCmdCompileAndSaveAllModules (126) which fails on uncompilable projects.
    RunCommand 280 can raise 2046 'not available now' without an applicable
    module context -- fall back to saving loaded modules one by one.
    Never raises.

    'Not available now' does NOT always come back as a trappable 2046: when
    Access is not the foreground application (typically because the VBE has
    focus -- e.g. straight after ac_compile_vba activated a code pane) it
    surfaces as a MODAL dialog instead, which blocks the COM call until a human
    clicks OK, wedging a routine ac_delete_object behind a box the caller never
    sees (@CaptainStormfield).  RunCommand is one of the blocking calls the
    dialog watchdog exists for, so run it under one.

    The watchdog waits out a grace period before it starts dismissing: a
    RunCommand that works returns in milliseconds, so only a genuinely blocked
    call ever reaches the dismissal loop.  That is deliberate -- on an attached
    instance a modal that appears with nothing blocking belongs to the
    interactive user and must not be clicked away (see the attached-instance
    policy in CLAUDE.md).
    """
    from .vba_exec import _dismiss_access_dialogs  # lazy -- circular

    done = threading.Event()
    dismissed: list = []
    watchdog = None
    try:
        _h = app.hWndAccessApp
        hwnd = int(_h() if callable(_h) else _h)
    except Exception:
        hwnd = 0

    def _watch():
        if done.wait(_SAVE_MODULES_GRACE):
            return
        while not done.is_set():
            try:
                if _dismiss_access_dialogs(hwnd):
                    dismissed.append(True)
            except Exception:
                pass
            done.wait(0.5)

    if hwnd:
        watchdog = threading.Thread(target=_watch, daemon=True)
        watchdog.start()

    ran_ok = False
    try:
        app.RunCommand(280)
        ran_ok = True
    except Exception:
        pass
    finally:
        done.set()
        # Join before reading `dismissed`: dismissing the dialog is exactly what
        # unblocks the COM call, so without the join this thread can win the
        # race and read an empty list.
        if watchdog is not None:
            watchdog.join(timeout=2)

    # A dismissed dialog means the command did not run -- fall through to the
    # per-module loop instead of trusting a save that never happened.
    if ran_ok and not dismissed:
        return
    try:
        mods = app.CurrentProject.AllModules
        for i in range(mods.Count):
            try:
                m = mods.Item(i)
                if m.IsLoaded:
                    app.DoCmd.Save(5, m.Name)  # acModule = 5
            except Exception:
                pass
    except Exception:
        pass


def ac_delete_object(
    db_path: str, object_type: str, object_name: str, confirm: bool = False,
) -> dict:
    """Deletes an Access object (module, form, report, query, macro) via DoCmd.DeleteObject."""
    if object_type not in AC_TYPE:
        raise ValueError(
            f"Invalid object_type '{object_type}'. Valid: {list(AC_TYPE)}"
        )
    if not confirm:
        raise ValueError(
            "Destructive operation: confirm=true is required to delete an object."
        )
    app = _Session.connect(db_path)
    try:
        _save_all_modules(app)
        app.DoCmd.DeleteObject(AC_TYPE[object_type], object_name)
    except Exception as exc:
        raise RuntimeError(
            f"Error deleting {object_type} '{object_name}': {exc}"
        )
    finally:
        invalidate_all_caches()
    return {
        "action": "deleted",
        "object_type": object_type,
        "object_name": object_name,
    }


# ---------------------------------------------------------------------------
# Get code (export)
# ---------------------------------------------------------------------------

def ac_get_code(db_path: str, object_type: str, name: str) -> str:
    """
    Exports an Access object to text and returns the content.
    For forms and reports, strips binary sections (PrtMip, PrtDevMode...)
    that are irrelevant for editing VBA/controls and represent 95% of the size.
    ac_set_code restores them automatically before importing.
    """
    if object_type not in AC_TYPE:
        raise ValueError(
            f"Invalid object_type '{object_type}'. Valid: {list(AC_TYPE)}"
        )
    app = _Session.connect(db_path)

    fd, tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_")
    os.close(fd)
    try:
        app.SaveAsText(AC_TYPE[object_type], name, tmp)
        text, _enc = read_tmp(tmp)
        if object_type in ("form", "report"):
            text = strip_binary_sections(text)
        return text
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass


# _split_code_behind has moved to helpers.split_code_behind — it was
# duplicated byte-for-byte in code.py and controls.py. Re-exported here
# under the old name for backwards compatibility within this module.
from .helpers import split_code_behind as _split_code_behind  # noqa: E402,F401


# ---------------------------------------------------------------------------
# Class module header injection (for ac_set_code object_type="class_module")
# ---------------------------------------------------------------------------
#
# Access distinguishes class vs standard modules in LoadFromText by the
# presence of the four Attribute VB_* lines (VB_GlobalNameSpace, VB_Creatable,
# VB_PredeclaredId, VB_Exposed) at the top of the text -- NOT by a
# "VERSION 1.0 CLASS" header.  That header is the format used by
# VBComponent.Export / VBComponents.Import (a different mechanism).  If
# LoadFromText receives text starting with "VERSION 1.0 CLASS", Access
# interprets those lines as literal VBA code and creates a *standard*
# module with garbage at the top.  Tested against Access 2016 on
# production DB 2026-04-08 — Type=2 only when the 4 attributes are present.

_VB_ATTR_RE = re.compile(r"^\s*Attribute\s+VB_GlobalNameSpace\s*=", re.IGNORECASE)
# Also detect the legacy (wrong) VERSION header so callers can't accidentally
# hand us a VBComponent.Export-style file — we'd strip it below.
_VERSION_CLASS_RE = re.compile(r"^\s*VERSION\s+\d+\.\d+\s+CLASS\s*$", re.IGNORECASE)


def _ensure_class_module_header(code: str, name: str) -> str:
    """Prepend the four Attribute VB_* lines if missing (class module marker).

    `Application.LoadFromText(acModule=5)` decides class vs standard by the
    presence of these four attribute lines at the top of the file:
        Attribute VB_GlobalNameSpace = False
        Attribute VB_Creatable = False
        Attribute VB_PredeclaredId = False
        Attribute VB_Exposed = False

    This helper:
      - strips a leading BOM (if any),
      - strips any `VERSION 1.0 CLASS` / `BEGIN` / `MultiUse` / `END` /
        `Attribute VB_Name = "..."` block that the user may have pasted from
        a VBComponent.Export file (wrong format for LoadFromText),
      - if `Attribute VB_GlobalNameSpace` is already present in the first
        handful of non-blank lines, returns code unchanged (round-trip safe),
      - otherwise prepends the 4 attribute lines,
      - normalises the body's line endings to LF (write_tmp converts them to
        the OS newline on write; see the note by the header below).
    """
    if code.startswith("\ufeff"):
        code = code.lstrip("\ufeff")

    # Strip VBComponent.Export header block if present (wrong format; Access
    # would interpret these lines as VBA code).  We scan at most 8 lines.
    lines = code.splitlines()
    if lines and _VERSION_CLASS_RE.match(lines[0] or ""):
        # Skip until we see either "END" (end of BEGIN block) or the first
        # Attribute VB_Name line (which we also strip — LoadFromText takes
        # the name as a parameter, Attribute VB_Name in the text is ignored
        # or conflicts).
        idx = 0
        saw_end = False
        for i, ln in enumerate(lines[:8]):
            stripped = ln.strip()
            if stripped.upper() == "END":
                saw_end = True
                idx = i + 1
                break
        if saw_end:
            lines = lines[idx:]
            # Also strip a leading Attribute VB_Name = "..." if present
            while lines and re.match(r'^\s*Attribute\s+VB_Name\s*=', lines[0], re.IGNORECASE):
                lines = lines[1:]
        code = "\n".join(lines)

    # Check if the 4 Attribute VB_* lines are already present at top
    first_lines = [ln for ln in code.splitlines()[:10] if ln.strip()]
    if any(_VB_ATTR_RE.match(ln) for ln in first_lines):
        # Normalise endings to LF (see note below), return unchanged header-wise
        body = code.replace("\r\n", "\n").replace("\r", "\n")
        if body and not body.endswith("\n"):
            body += "\n"
        return body

    # NOTE: emit LF-only line endings.  write_tmp() opens the temp file in text
    # mode, so on write Python translates each "\n" to the OS newline ("\r\n"
    # on Windows).  Returning "\r\n" here would be translated a second time to
    # "\r\r\n", which LoadFromText renders as a blank line after every line
    # (issue #44).  Standard modules skip this helper, which is why only class
    # modules were double-spaced.
    header = (
        "Attribute VB_GlobalNameSpace = False\n"
        "Attribute VB_Creatable = False\n"
        "Attribute VB_PredeclaredId = False\n"
        "Attribute VB_Exposed = False\n"
    )

    # Normalise body to LF and ensure trailing newline
    body = code.replace("\r\n", "\n").replace("\r", "\n")
    if body and not body.endswith("\n"):
        body += "\n"

    return header + body


# ---------------------------------------------------------------------------
# Inject VBA after import
# ---------------------------------------------------------------------------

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

    # 3. Inject code via VBE (lazy import from .vbe)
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
    has_compare = any(re.match(r'^\s*Option\s+Compare', l, re.I) for l in vba_lines)
    has_explicit = any(re.match(r'^\s*Option\s+Explicit', l, re.I) for l in vba_lines)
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


# ---------------------------------------------------------------------------
# Set code (import)
# ---------------------------------------------------------------------------

def ac_set_code(db_path: str, object_type: str, name: str, code: str) -> str:
    """
    Imports text as an Access object definition (creates or overwrites).
    For forms and reports, automatically re-injects binary sections
    (PrtMip, PrtDevMode...) from the current export, so the caller doesn't need
    to include them in the code they send.

    If the code contains a CodeBehindForm/CodeBehindReport section, it is automatically
    split: first the form/report is imported without VBA, then the VBA code is injected
    via VBE (avoiding encoding issues with LoadFromText).

    **VBA-only shortcut for existing forms/reports** (v0.7.38):
    If the caller passes only VBA code (starts with Option/Sub/Function/etc.,
    no `Version =`, `Begin Form`, etc.) for an existing form/report, the layout
    is preserved and the VBA is injected via VBE — no LoadFromText round-trip
    that would otherwise fail with "errors while importing" on forms that have
    not yet been exported to text (e.g. just created with ac_create_form).

    object_type='class_module' creates a VBA class module: the canonical
    `VERSION 1.0 CLASS` header is prepended automatically if missing.
    """
    valid_types = set(AC_TYPE) | {"class_module"}
    if object_type not in valid_types:
        raise ValueError(
            f"Invalid object_type '{object_type}'. Valid: {sorted(valid_types)}"
        )
    # class_module re-uses acModule (5) but with a different text header
    _ac_type_code = AC_TYPE["module"] if object_type == "class_module" else AC_TYPE[object_type]
    app = _Session.connect(db_path)

    # Split CodeBehindForm/CodeBehindReport if present
    vba_code = ""
    if object_type in ("form", "report"):
        # Shortcut: if the caller passes VBA-only code for an existing
        # form/report, inject it via VBE instead of re-importing the whole
        # form definition (which fails for freshly-created forms with no
        # prior SaveAsText baseline).
        if _looks_like_vba_only(code):
            if not _object_exists(app, object_type, name):
                # Without this check the VBA-only text would fall through to
                # LoadFromText and die with an opaque "errors while importing".
                raise ValueError(
                    f"{object_type} '{name}' does not exist — VBA-only code can "
                    f"only be injected into an existing {object_type}. Create it "
                    f"first (access_create_form) or pass a full definition "
                    f"(starting with 'Version =' / 'Begin {object_type.capitalize()}')."
                )
            _inject_vba_after_import(app, object_type, name, code)
            invalidate_object_caches(object_type, name)
            return (
                f"OK: VBA injected into existing {object_type} '{name}' "
                f"via VBE (layout preserved, no LoadFromText round-trip)"
            )

        code, vba_code = _split_code_behind(code)
        # Remove HasModule from form text — it will be activated when injecting VBA
        if vba_code:
            code = re.sub(r"^\s*HasModule\s*=.*$", "", code, flags=re.MULTILINE)

    # If the code doesn't contain binary sections (returned by ac_get_code
    # with filtering active), restore them from the current form/report.
    if object_type in ("form", "report") and not any(
        s in code for s in BINARY_SECTIONS
    ):
        log.info("ac_set_code: restoring binary sections for '%s'", name)
        code = restore_binary_sections(app, object_type, name, code)

    # Ensure class module header is present (no-op if already there)
    if object_type == "class_module":
        code = _ensure_class_module_header(code, name)

    # Backup existing object in case import fails
    backup_tmp = None
    if object_type in ("form", "report", "module", "class_module"):
        try:
            fd_bk, backup_tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_bk_")
            os.close(fd_bk)
            app.SaveAsText(_ac_type_code, name, backup_tmp)
        except Exception:
            # Doesn't exist yet — no backup needed
            if backup_tmp:
                try:
                    os.unlink(backup_tmp)
                except OSError:
                    pass
            backup_tmp = None

    fd, tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_")
    os.close(fd)
    try:
        # VBA modules (.bas and class modules) expect the system ANSI codepage
        # (cp1252 on Western Windows, cp1253 on Greek, etc.);
        # forms/reports/queries/macros expect UTF-16LE with BOM
        if object_type in ("module", "class_module"):
            import locale
            enc = locale.getpreferredencoding(False) or "cp1252"
        else:
            enc = "utf-16"
        write_tmp(tmp, code, encoding=enc)
        try:
            app.LoadFromText(_ac_type_code, name, tmp)
        except Exception as import_exc:
            # Restaurar backup si existe
            if backup_tmp and os.path.exists(backup_tmp):
                log.warning("ac_set_code: import failed, restoring backup for '%s'", name)
                try:
                    app.LoadFromText(_ac_type_code, name, backup_tmp)
                except Exception:
                    log.error("ac_set_code: could not restore backup for '%s'", name)
            raise import_exc

        # Invalidate caches for this object (code and controls changed).
        # class_module also aliases the "module" key because access_get_code
        # and _get_code_module read via the "module" key for all .bas modules.
        invalidate_object_caches(object_type, name)
        if object_type == "class_module":
            invalidate_object_caches("module", name)

        # Inject VBA if there was CodeBehindForm
        vba_msg = ""
        if vba_code:
            _inject_vba_after_import(app, object_type, name, vba_code)
            vba_msg = " (with VBA injected via VBE)"

        return f"OK: '{name}' ({object_type}) imported successfully into {db_path}{vba_msg}"
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        if backup_tmp:
            try:
                os.unlink(backup_tmp)
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Create form / report
# ---------------------------------------------------------------------------

def create_design_object(db_path: str, object_type: str, name: str, configure) -> dict:
    """Creates a form or report avoiding the 'Save As' MsgBox that blocks COM.

    CreateForm()/CreateReport() give it an auto name (Form1, Report1...).
    DoCmd.Save saves with that name (no dialog).
    DoCmd.Close with acSaveNo closes (already saved, no dialog).
    DoCmd.Rename renames to the desired name.

    `configure(app, obj)` runs while it is still open in Design view, and returns
    what to add to the result.  If anything fails the object is deleted.

    An existing name is refused: DoCmd.Rename would replace that object silently.
    """
    ac_type = AC_TYPE[object_type]
    app = _Session.connect(db_path)
    if _object_exists(app, object_type, name):
        raise ValueError(
            f"A {object_type} named '{name}' already exists. Use another name, "
            f"or delete it first with access_delete_object.")
    auto_name = None
    try:
        obj = app.CreateForm() if object_type == "form" else app.CreateReport()
        auto_name = obj.Name
        result = configure(app, obj)
        app.DoCmd.Save(ac_type, auto_name)
        app.DoCmd.Close(ac_type, auto_name, AC_SAVE_NO)
        if auto_name != name:
            app.DoCmd.Rename(name, ac_type, auto_name)
        return {"name": name, "created_from": auto_name, **result}
    except Exception as exc:
        if auto_name:
            try:
                app.DoCmd.Close(ac_type, auto_name, AC_SAVE_NO)
            except Exception:
                pass
            try:
                app.DoCmd.DeleteObject(ac_type, auto_name)
            except Exception:
                pass
        raise RuntimeError(f"Error creating {object_type} '{name}': {exc}")
    finally:
        invalidate_all_caches()


def ac_create_form(
    db_path: str,
    form_name: str,
    has_header: bool = False,
    record_source: str | None = None,
    default_view: int | None = None,
) -> dict:
    """Creates a new form.

    Optional `record_source` binds the form to a table/query.
    Optional `default_view` sets the initial view (0=Single, 1=Continuous, 2=Datasheet,
    3=PivotTable, 4=PivotChart, 5=Split, 6=Split datasheet). For continuous/datasheet
    subforms you typically want 1 or 2.

    CreateForm() copies the sections of the database's template form, if it has
    one, so the new form may start out with a Form Header/Footer. It is kept,
    and the returned `has_header` says what the form really has.
    """
    from .controls import _has_section
    from .sections import set_header_footer

    def configure(app: Any, form: Any) -> dict:
        if has_header:
            set_header_footer(app, form, "form", "header_footer", True)
        result: dict = {"has_header": _has_section(form, "FormHeader")}
        if record_source is not None:
            try:
                form.RecordSource = record_source
            except Exception as exc:
                raise RuntimeError(
                    f"Failed to set RecordSource='{record_source}': {exc}"
                )
            result["record_source"] = record_source
        if default_view is not None:
            try:
                form.DefaultView = int(default_view)
            except Exception as exc:
                raise RuntimeError(
                    f"Failed to set DefaultView={default_view}: {exc}"
                )
            result["default_view"] = int(default_view)
        return result

    return create_design_object(db_path, "form", form_name, configure)


# ---------------------------------------------------------------------------
# Export structure
# ---------------------------------------------------------------------------

def ac_export_structure(db_path: str, output_path: str | None = None) -> str:
    """
    Generates a Markdown file with the complete database structure:
    VBA modules with their function signatures, forms, reports and queries.
    """
    from datetime import datetime

    if output_path is None:
        output_path = str(Path(db_path).parent / "db_structure.md")

    objects = ac_list_objects(db_path, "all")
    modules  = objects.get("module",  [])
    forms    = objects.get("form",    [])
    reports  = objects.get("report",  [])
    queries  = objects.get("query",   [])
    macros   = objects.get("macro",   [])

    lines: list[str] = []
    lines.append(f"# Structure of `{Path(db_path).name}`")
    lines.append(f"\n**Path**: `{db_path}`  ")
    lines.append(f"**Generated**: {datetime.now().strftime('%Y-%m-%d %H:%M')}  ")
    lines.append(
        f"**Summary**: {len(modules)} modules · {len(forms)} forms · "
        f"{len(reports)} reports · {len(queries)} queries · {len(macros)} macros\n"
    )

    # -- VBA Modules with signatures --
    # Read modules via VBE (no SaveAsText/disk) and warming up the code cache
    # Lazy imports from .vbe
    from .vbe import _get_code_module, _cm_all_code

    app = _Session.connect(db_path)
    lines.append(f"## VBA Modules ({len(modules)})\n")
    for mod_name in modules:
        lines.append(f"### `{mod_name}`")
        try:
            cm = _get_code_module(app, "module", mod_name)
            cache_key = f"module:{mod_name}"
            code = _cm_all_code(cm, cache_key)
            sigs = []
            for line in code.splitlines():
                stripped = line.strip()
                if re.match(
                    r"^(Public\s+|Private\s+|Friend\s+)?(Function|Sub)\s+\w+",
                    stripped,
                    re.IGNORECASE,
                ):
                    sigs.append(f"  - `{stripped}`")
            if sigs:
                lines.extend(sigs)
            else:
                lines.append("  *(no public functions/subs)*")
        except Exception as exc:
            lines.append(f"  *(error reading: {exc})*")
        lines.append("")

    # -- Forms --
    lines.append(f"## Forms ({len(forms)})\n")
    if forms:
        for name in forms:
            lines.append(f"- `{name}`")
    else:
        lines.append("*(none)*")
    lines.append("")

    # -- Reports --
    lines.append(f"## Reports ({len(reports)})\n")
    if reports:
        for name in reports:
            lines.append(f"- `{name}`")
    else:
        lines.append("*(none)*")
    lines.append("")

    # -- Queries --
    lines.append(f"## Queries ({len(queries)})\n")
    if queries:
        for name in queries:
            lines.append(f"- `{name}`")
    else:
        lines.append("*(none)*")
    lines.append("")

    # -- Macros --
    if macros:
        lines.append(f"## Macros ({len(macros)})\n")
        for name in macros:
            lines.append(f"- `{name}`")
        lines.append("")

    content = "\n".join(lines)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)

    return f"[Saved to `{output_path}`]\n\n{content}"


# ---------------------------------------------------------------------------
# Clone object (form/report/module/class_module/query/macro)
# ---------------------------------------------------------------------------

# Object types whose containers expose AllX collections for existence checks
_CONTAINER_BY_TYPE = {
    "table":  ("CurrentData",    "AllTables"),
    "query":  ("CurrentData",    "AllQueries"),
    "form":   ("CurrentProject", "AllForms"),
    "report": ("CurrentProject", "AllReports"),
    "macro":  ("CurrentProject", "AllMacros"),
    "module": ("CurrentProject", "AllModules"),
    # class_module shares the modules container (LoadFromText uses acModule)
    "class_module": ("CurrentProject", "AllModules"),
}


def _object_exists(app: Any, object_type: str, name: str) -> bool:
    """Best-effort existence check against the AllX collection for `object_type`."""
    parent, attr = _CONTAINER_BY_TYPE.get(object_type, (None, None))
    if not parent or not attr:
        return False
    try:
        coll = getattr(getattr(app, parent), attr)
        for i in range(coll.Count):
            try:
                if coll.Item(i).Name.lower() == name.lower():
                    return True
            except Exception:
                continue
    except Exception:
        return False
    return False


def ac_clone_object(
    db_path: str,
    object_type: str,
    source_name: str,
    target_name: str,
    overwrite: bool = False,
) -> dict:
    """Clone an Access object to a new name.

    Internally: SaveAsText (RAW — does NOT strip binary sections, unlike
    ac_get_code) -> read text -> ac_set_code(target_name, text). Binary
    sections (PrtMip / PrtDevMode / NameMap / GUID) ride along inside the
    text, so ac_set_code's restore-from-current logic stays out of the way
    (see code.py:348 — restoration only runs when binaries are missing).

    For class_module we re-apply _ensure_class_module_header on the cloned
    text so the implicit VB_Name / Attribute block stays consistent.
    """
    valid_types = set(AC_TYPE) | {"class_module"}
    if object_type not in valid_types:
        raise ValueError(
            f"Invalid object_type '{object_type}'. Valid: {sorted(valid_types)}"
        )
    if not source_name or not target_name:
        raise ValueError("source_name and target_name are required")
    if source_name == target_name:
        raise ValueError("source_name and target_name must differ")

    app = _Session.connect(db_path)
    _ac_type_code = AC_TYPE["module"] if object_type == "class_module" else AC_TYPE[object_type]

    # Verify source exists; SaveAsText is the canonical sanity check (matches
    # the way other tools test object presence indirectly).
    if not _object_exists(app, object_type, source_name):
        raise ValueError(
            f"Source {object_type} '{source_name}' not found in {db_path}"
        )

    # Resolve overwrite policy BEFORE we read the source, so we don't waste
    # work on a doomed clone.
    target_existed = _object_exists(app, object_type, target_name)
    if target_existed and not overwrite:
        raise ValueError(
            f"Target {object_type} '{target_name}' already exists. "
            "Pass overwrite=true to replace it."
        )

    # Raw export — NO strip_binary_sections, so PrtMip / NameMap / GUID stay
    # in the text and travel to the clone unchanged.
    fd, tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_clone_")
    os.close(fd)
    try:
        app.SaveAsText(_ac_type_code, source_name, tmp)
        text, _enc = read_tmp(tmp)
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass

    if not text.strip():
        raise RuntimeError(
            f"SaveAsText returned empty text for '{source_name}' — refusing to clone"
        )

    if object_type == "class_module":
        text = _ensure_class_module_header(text, target_name)

    # Replace target via ac_delete_object when overwrite is requested.  Use
    # the same _ac_type_code dance that ac_set_code uses for class_module.
    if target_existed and overwrite:
        try:
            app.DoCmd.DeleteObject(_ac_type_code, target_name)
        except Exception as exc:
            raise RuntimeError(
                f"Could not delete existing {object_type} '{target_name}' "
                f"before overwrite: {exc}"
            )
        invalidate_all_caches()

    ac_set_code(db_path, object_type, target_name, text)

    return {
        "action": "cloned",
        "object_type": object_type,
        "source": source_name,
        "target": target_name,
        "overwritten": target_existed and overwrite,
    }
