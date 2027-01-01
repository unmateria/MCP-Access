"""
Tool dispatcher: routes tool names to implementation functions.
"""

import json
import time
import traceback

from .core import _Session, log
from .security import code_exec_enabled, CODE_EXEC_TOOLS, code_exec_denied_message

from .vbe import (
    ac_vbe_get_lines, ac_vbe_get_proc, ac_vbe_module_info,
    ac_vbe_replace_lines, ac_vbe_find, ac_vbe_search_all,
    ac_search_queries, ac_vbe_replace_proc, ac_vbe_patch_proc,
    ac_vbe_append, ac_vbe_check_syntax, ac_find_usages, ac_find_definition,
)
from .controls import (
    ac_list_controls, ac_get_control, ac_search_controls, ac_create_control,
    ac_delete_control, ac_set_control_props, ac_set_form_property,
    ac_get_form_property, ac_set_multiple_controls,
    ac_export_text, ac_import_text, ac_manage_tab_order,
)
from .code import (
    ac_list_objects, ac_get_code, ac_set_code, ac_delete_object,
    ac_create_form, ac_export_structure, ac_clone_object,
)
from .build_form import ac_build_form
from .format_conditions import ac_manage_format_conditions
from .sections import ac_create_report, ac_create_group_level, ac_set_header_footer
from .database import (
    ac_create_database, ac_create_table, ac_alter_table, ac_table_info,
)
from .sql import ac_execute_sql, ac_execute_batch, ac_manage_query, ac_search_data
from .properties import (
    ac_get_db_property, ac_set_db_property,
    ac_get_field_properties, ac_set_field_property,
    ac_list_startup_options,
)
from .relations import (
    ac_list_linked_tables, ac_relink_table,
    ac_list_relationships, ac_create_relationship, ac_delete_relationship,
    ac_list_references, ac_manage_reference,
    ac_list_indexes, ac_manage_index,
)
from .lint import ac_lint_form
from .maintenance import ac_compact_repair, ac_decompile_compact
from .vba_exec import ac_run_macro, ac_run_vba, ac_eval_vba
from .compile import ac_compile_vba
from .export import ac_output_report, ac_transfer_data
from .ui import ac_screenshot, ac_ui_click, ac_ui_type
from .tips import ac_tips


def _new_lines_to_code(val):
    """Normalise a ``new_lines`` alias into a ``new_code`` string.

    ``new_lines`` is accepted as a convenience alias for ``new_code`` so callers
    can pass a list of lines instead of a single embedded-newline string (and so
    a misnamed-arg call no longer silently degrades to a destructive delete).
    Returns the joined code, or ``None`` when no usable value is present. Tolerates
    string-serialising clients that send the list as a JSON-encoded string."""
    if val is None:
        return None
    if isinstance(val, str):
        stripped = val.strip()
        if stripped.startswith("["):
            try:
                parsed = json.loads(stripped)
                if isinstance(parsed, list):
                    val = parsed
            except (ValueError, TypeError):
                pass
        if isinstance(val, str):
            return val  # plain string: treat as new_code verbatim
    if isinstance(val, list):
        return "\n".join("" if x is None else str(x) for x in val)
    return str(val)


def call_tool_sync(name: str, arguments: dict) -> str:
    """Synchronous tool dispatcher -- runs in a thread to avoid blocking the event loop."""
    # Tell the global dialog watchdog that a tool call is running, so it may
    # dismiss a dialog that blocks it. Set here rather than in the async
    # wrapper: overlapping or cancelled calls would clear it too early there,
    # and scripts that call this function directly never set it (issue #46).
    _Session._tool_started = time.monotonic()
    try:
        # Capability gate: reject code-execution tools before touching COM when
        # the operator has not opted in. This runs first so a client that calls
        # the name directly (without seeing it advertised) is still refused.
        if name in CODE_EXEC_TOOLS and not code_exec_enabled():
            return json.dumps(code_exec_denied_message(name), ensure_ascii=False, indent=2)

        if name == "access_list_objects":
            result = ac_list_objects(
                arguments["db_path"],
                arguments.get("object_type", "all"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_get_code":
            text = ac_get_code(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
            )

        elif name == "access_set_code":
            text = ac_set_code(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["code"],
            )

        elif name == "access_execute_sql":
            result = ac_execute_sql(
                arguments["db_path"],
                arguments["sql"],
                int(arguments.get("limit", 500)),
                bool(arguments.get("confirm_destructive", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_table_info":
            result = ac_table_info(arguments["db_path"], arguments["table_name"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_export_structure":
            text = ac_export_structure(
                arguments["db_path"],
                arguments.get("output_path"),
            )

        elif name == "access_close":
            text = _Session.quit()

        # -- VBE line-level -----------------------------------------------
        elif name == "access_vbe_get_lines":
            text = ac_vbe_get_lines(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                int(arguments["start_line"]),
                count=int(arguments["count"]) if "count" in arguments else None,
                end_line=int(arguments["end_line"]) if "end_line" in arguments else None,
            )

        elif name == "access_vbe_get_proc":
            result = ac_vbe_get_proc(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["proc_name"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_vbe_module_info":
            result = ac_vbe_module_info(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_vbe_replace_lines":
            ops = arguments.get("operations")
            if ops:
                # Per-op new_lines is an alias for new_code (don't override an
                # explicit new_code already in the op).
                for op in ops:
                    if "new_code" not in op and "new_lines" in op:
                        nc = _new_lines_to_code(op.get("new_lines"))
                        if nc is not None:
                            op["new_code"] = nc
            # Single mode: new_lines alias → new_code (only when new_code absent/empty).
            new_code = arguments.get("new_code", "")
            if not new_code and "new_lines" in arguments:
                nc = _new_lines_to_code(arguments.get("new_lines"))
                if nc is not None:
                    new_code = nc
            text = ac_vbe_replace_lines(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                int(arguments.get("start_line", 0)),
                int(arguments.get("count", 0)),
                new_code,
                operations=ops,
            )

        elif name == "access_vbe_find":
            result = ac_vbe_find(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["search_text"],
                bool(arguments.get("match_case", False)),
                bool(arguments.get("use_regex", False)),
                proc_name=arguments.get("proc_name", ""),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_vbe_search_all":
            result = ac_vbe_search_all(
                arguments["db_path"],
                arguments["search_text"],
                bool(arguments.get("match_case", False)),
                int(arguments.get("max_results", 100)),
                bool(arguments.get("use_regex", False)),
                int(arguments.get("context_lines", 0)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_search_queries":
            result = ac_search_queries(
                arguments["db_path"],
                arguments["search_text"],
                bool(arguments.get("match_case", False)),
                int(arguments.get("max_results", 100)),
                bool(arguments.get("use_regex", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_vbe_replace_proc":
            text = ac_vbe_replace_proc(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["proc_name"],
                arguments["new_code"],
            )

        elif name == "access_vbe_patch_proc":
            text = ac_vbe_patch_proc(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["proc_name"],
                arguments["patches"],
                # atomic defaults to TRUE — do not copy the `, False)` pattern
                # used by the other boolean arguments in this dispatcher.
                bool(arguments.get("atomic", True)),
                bool(arguments.get("require_unique", False)),
                bool(arguments.get("match_case", False)),
            )

        elif name == "access_vbe_check_syntax":
            result = ac_vbe_check_syntax(
                arguments["db_path"],
                arguments.get("object_type"),
                arguments.get("object_name"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_vbe_append":
            text = ac_vbe_append(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["code"],
            )

        # -- Control-level ------------------------------------------------
        elif name == "access_list_controls":
            result = ac_list_controls(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments.get("fields"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_get_control":
            result = ac_get_control(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["control_name"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_search_controls":
            result = ac_search_controls(
                arguments["db_path"],
                arguments["search_text"],
                bool(arguments.get("match_case", False)),
                int(arguments.get("max_results", 100)),
                bool(arguments.get("use_regex", False)),
                arguments.get("object_type", "all"),
                arguments.get("properties"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_create_control":
            result = ac_create_control(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["control_type"],
                dict(arguments.get("props", {})),
                class_name=arguments.get("class_name"),
                control_name=arguments.get("control_name"),
                skip_lint=bool(arguments.get("skip_lint", False)),
                snap_to_grid=bool(arguments.get("snap_to_grid", False)),
                full_lint=bool(arguments.get("full_lint", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_delete_control":
            text = ac_delete_control(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["control_name"],
            )

        elif name == "access_export_text":
            result = ac_export_text(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["output_path"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_import_text":
            result = ac_import_text(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["input_path"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_set_control_props":
            result = ac_set_control_props(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["control_name"],
                dict(arguments.get("props", {})),
                skip_lint=bool(arguments.get("skip_lint", False)),
                snap_to_grid=bool(arguments.get("snap_to_grid", False)),
                full_lint=bool(arguments.get("full_lint", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_set_form_property":
            result = ac_set_form_property(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                dict(arguments.get("props", {})),
                section=arguments.get("section"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Database properties ------------------------------------------
        elif name == "access_get_db_property":
            result = ac_get_db_property(arguments["db_path"], arguments["name"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_set_db_property":
            result = ac_set_db_property(
                arguments["db_path"],
                arguments["name"],
                arguments["value"],
                arguments.get("prop_type"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Linked tables ------------------------------------------------
        elif name == "access_list_linked_tables":
            result = ac_list_linked_tables(
                arguments["db_path"],
                arguments.get("name"),
                bool(arguments.get("names_only", False)),
                bool(arguments.get("mask_password", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_relink_table":
            result = ac_relink_table(
                arguments["db_path"],
                arguments["table_name"],
                arguments.get("new_connect"),
                bool(arguments.get("relink_all", False)),
                bool(arguments.get("refresh", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Relationships ------------------------------------------------
        elif name == "access_list_relationships":
            result = ac_list_relationships(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_create_relationship":
            result = ac_create_relationship(
                arguments["db_path"],
                arguments["name"],
                arguments["table"],
                arguments["foreign_table"],
                arguments["fields"],
                int(arguments.get("attributes", 0)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_delete_relationship":
            result = ac_delete_relationship(
                arguments["db_path"],
                arguments["name"],
                confirm=bool(arguments.get("confirm", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- VBA References -----------------------------------------------
        elif name == "access_list_references":
            result = ac_list_references(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_manage_reference":
            result = ac_manage_reference(
                arguments["db_path"],
                arguments["action"],
                name=arguments.get("name"),
                path=arguments.get("path"),
                guid=arguments.get("guid"),
                major=int(arguments.get("major", 0)),
                minor=int(arguments.get("minor", 0)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Compact & Repair ---------------------------------------------
        elif name == "access_compact_repair":
            result = ac_compact_repair(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_decompile_compact":
            result = ac_decompile_compact(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Query management ---------------------------------------------
        elif name == "access_manage_query":
            result = ac_manage_query(
                arguments["db_path"],
                arguments["action"],
                arguments["query_name"],
                sql=arguments.get("sql"),
                new_name=arguments.get("new_name"),
                confirm=bool(arguments.get("confirm", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Indexes ------------------------------------------------------
        elif name == "access_list_indexes":
            result = ac_list_indexes(arguments["db_path"], arguments["table_name"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_manage_index":
            result = ac_manage_index(
                arguments["db_path"],
                arguments["table_name"],
                arguments["action"],
                arguments["index_name"],
                fields=arguments.get("fields"),
                primary=bool(arguments.get("primary", False)),
                unique=bool(arguments.get("unique", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Compile VBA --------------------------------------------------
        elif name == "access_compile_vba":
            result = ac_compile_vba(arguments["db_path"], timeout=arguments.get("timeout"))
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Run macro ----------------------------------------------------
        elif name == "access_run_macro":
            result = ac_run_macro(arguments["db_path"], arguments["macro_name"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Output report ------------------------------------------------
        elif name == "access_output_report":
            result = ac_output_report(
                arguments["db_path"],
                arguments["report_name"],
                output_path=arguments.get("output_path"),
                fmt=arguments.get("format", "pdf"),
                overwrite=bool(arguments.get("overwrite", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Transfer data ------------------------------------------------
        elif name == "access_transfer_data":
            result = ac_transfer_data(
                arguments["db_path"],
                arguments["action"],
                arguments["file_path"],
                arguments["table_name"],
                has_headers=bool(arguments.get("has_headers", True)),
                file_type=arguments.get("file_type", "xlsx"),
                range_=arguments.get("range"),
                spec_name=arguments.get("spec_name"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Field properties ---------------------------------------------
        elif name == "access_get_field_properties":
            result = ac_get_field_properties(
                arguments["db_path"],
                arguments["table_name"],
                arguments["field_name"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_set_field_property":
            result = ac_set_field_property(
                arguments["db_path"],
                arguments["table_name"],
                arguments["field_name"],
                arguments["property_name"],
                arguments["value"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Startup options ----------------------------------------------
        elif name == "access_list_startup_options":
            result = ac_list_startup_options(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Create database ----------------------------------------------
        elif name == "access_create_database":
            result = ac_create_database(arguments["db_path"])
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Create table via DAO -----------------------------------------
        elif name == "access_create_table":
            result = ac_create_table(
                arguments["db_path"],
                arguments["table_name"],
                arguments["fields"],
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Alter table via DAO ------------------------------------------
        elif name == "access_alter_table":
            result = ac_alter_table(
                arguments["db_path"],
                arguments["table_name"],
                arguments["action"],
                arguments["field_name"],
                new_name=arguments.get("new_name"),
                field_type=arguments.get("field_type", "text"),
                size=int(arguments.get("size", 0)),
                required=bool(arguments.get("required", False)),
                default=arguments.get("default"),
                description=arguments.get("description"),
                confirm=bool(arguments.get("confirm", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Create form --------------------------------------------------
        elif name == "access_create_form":
            result = ac_create_form(
                arguments["db_path"],
                arguments["form_name"],
                has_header=bool(arguments.get("has_header", False)),
                record_source=arguments.get("record_source"),
                default_view=arguments.get("default_view"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_create_report":
            result = ac_create_report(
                arguments["db_path"],
                arguments["report_name"],
                record_source=arguments.get("record_source"),
                report_header=arguments.get("report_header"),
                page_header=arguments.get("page_header"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_create_group_level":
            result = ac_create_group_level(
                arguments["db_path"],
                arguments["report_name"],
                arguments["expression"],
                header=bool(arguments.get("header", False)),
                footer=bool(arguments.get("footer", False)),
                sort_order=arguments.get("sort_order"),
                group_on=arguments.get("group_on"),
                group_interval=arguments.get("group_interval"),
                keep_together=arguments.get("keep_together"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_set_header_footer":
            result = ac_set_header_footer(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                header_footer=arguments.get("header_footer"),
                page_header_footer=arguments.get("page_header_footer"),
                confirm=bool(arguments.get("confirm", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_build_form":
            result = ac_build_form(
                arguments["db_path"],
                arguments["form_name"],
                record_source=arguments.get("record_source"),
                title=arguments.get("title"),
                fields=arguments.get("fields"),
                actions=arguments.get("actions"),
                layout=arguments.get("layout", "single"),
                default_view=arguments.get("default_view"),
                theme=arguments.get("theme", "light"),
                overwrite=bool(arguments.get("overwrite", False)),
                skip_lint=bool(arguments.get("skip_lint", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Delete object ------------------------------------------------
        elif name == "access_delete_object":
            result = ac_delete_object(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                confirm=bool(arguments.get("confirm", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Run VBA ------------------------------------------------------
        elif name == "access_run_vba":
            result = ac_run_vba(
                arguments["db_path"],
                arguments["procedure"],
                args=arguments.get("args"),
                timeout=arguments.get("timeout"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Eval VBA -----------------------------------------------------
        elif name == "access_eval_vba":
            result = ac_eval_vba(
                arguments["db_path"],
                arguments["expression"],
                timeout=arguments.get("timeout"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Find usages --------------------------------------------------
        elif name == "access_find_usages":
            result = ac_find_usages(
                arguments["db_path"],
                arguments["search_text"],
                bool(arguments.get("match_case", False)),
                int(arguments.get("max_results", 200)),
                bool(arguments.get("use_regex", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Find definition (Go To Definition) ---------------------------
        elif name == "access_find_definition":
            result = ac_find_definition(
                arguments["db_path"],
                arguments["symbol"],
                kinds=arguments.get("kinds"),
                match_case=bool(arguments.get("match_case", False)),
                scan_types=arguments.get("scan_types"),
                first_only=bool(arguments.get("first_only", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Batch SQL ----------------------------------------------------
        elif name == "access_execute_batch":
            result = ac_execute_batch(
                arguments["db_path"],
                arguments["statements"],
                stop_on_error=bool(arguments.get("stop_on_error", True)),
                confirm_destructive=bool(arguments.get("confirm_destructive", False)),
                limit=int(arguments.get("limit", 100)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Get form/report property -------------------------------------
        elif name == "access_get_form_property":
            result = ac_get_form_property(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                property_names=arguments.get("property_names"),
                section=arguments.get("section"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Set multiple controls ----------------------------------------
        elif name == "access_set_multiple_controls":
            result = ac_set_multiple_controls(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["controls"],
                skip_lint=bool(arguments.get("skip_lint", False)),
                full_lint=bool(arguments.get("full_lint", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_lint_form":
            result = ac_lint_form(
                arguments["db_path"],
                arguments.get("object_type", "form"),
                arguments["object_name"],
                rules=arguments.get("rules"),
                measure=arguments.get("measure", "auto"),
                include_screenshot=bool(arguments.get("include_screenshot", False)),
                max_violations=int(arguments.get("max_violations", 200)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Tips ---------------------------------------------------------
        elif name == "access_tips":
            result = ac_tips(arguments.get("topic", ""))
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Screenshot + UI Automation -----------------------------------
        elif name == "access_screenshot":
            result = ac_screenshot(
                arguments["db_path"],
                object_type=arguments.get("object_type", ""),
                object_name=arguments.get("object_name", ""),
                output_path=arguments.get("output_path", ""),
                wait_ms=int(arguments.get("wait_ms", 300)),
                max_width=int(arguments.get("max_width", 1920)),
                open_timeout_sec=int(arguments.get("open_timeout_sec", 30)),
                view=arguments.get("view", "normal"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_ui_click":
            result = ac_ui_click(
                arguments["db_path"],
                x=int(arguments["x"]),
                y=int(arguments["y"]),
                image_width=int(arguments["image_width"]),
                click_type=arguments.get("click_type", "left"),
                wait_after_ms=int(arguments.get("wait_after_ms", 200)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Search data --------------------------------------------------
        elif name == "access_search_data":
            result = ac_search_data(
                arguments["db_path"],
                arguments["search_text"],
                tables=arguments.get("tables"),
                max_results_per_table=int(arguments.get("max_results_per_table", 50)),
                max_results_total=int(arguments.get("max_results_total", 500)),
                match_case=bool(arguments.get("match_case", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Clone object -------------------------------------------------
        elif name == "access_clone_object":
            result = ac_clone_object(
                arguments["db_path"],
                arguments["object_type"],
                arguments["source_name"],
                arguments["target_name"],
                overwrite=bool(arguments.get("overwrite", False)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Tab order ----------------------------------------------------
        elif name == "access_manage_tab_order":
            result = ac_manage_tab_order(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["action"],
                tab_order=arguments.get("tab_order"),
                section=arguments.get("section"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        # -- Conditional formatting ---------------------------------------
        elif name == "access_manage_format_conditions":
            result = ac_manage_format_conditions(
                arguments["db_path"],
                arguments["object_type"],
                arguments["object_name"],
                arguments["control_name"],
                arguments["action"],
                rule_type=arguments.get("type"),
                operator=arguments.get("operator"),
                expression1=arguments.get("expression1"),
                expression2=arguments.get("expression2"),
                props=arguments.get("props"),
                index=arguments.get("index"),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        elif name == "access_ui_type":
            result = ac_ui_type(
                arguments["db_path"],
                text=arguments.get("text", ""),
                key=arguments.get("key", ""),
                modifiers=arguments.get("modifiers", ""),
                wait_after_ms=int(arguments.get("wait_after_ms", 100)),
            )
            text = json.dumps(result, ensure_ascii=False, indent=2)

        else:
            text = f"ERROR: unknown tool '{name}'"

    except Exception as exc:
        log.error("Error in %s: %s", name, exc, exc_info=True)

        # Build detailed error message for the LLM
        tb_lines = traceback.format_exc().splitlines()

        # Create safe representation of arguments (hide full code).  Guard
        # against non-string `code` so we don't TypeError inside the except
        # handler and lose the original exception.
        safe_args_display = {}
        for k, v in arguments.items():
            if k == "code" and isinstance(v, str):
                safe_args_display[k] = f"<VBA code provided: length {len(v)} chars>"
            else:
                safe_args_display[k] = v

        error_msg = (
            f"ERROR in tool '{name}'\n"
            f"Type: {type(exc).__name__}\n"
            f"Message: {exc}\n\n"
            f"Arguments received:\n{json.dumps(safe_args_display, indent=2, ensure_ascii=False)}\n\n"
            f"Stack trace (last 5 lines):\n" + "\n".join(tb_lines[-5:])
        )
        text = error_msg

    finally:
        # Idle again: from here on, dialogs belong to the interactive user.
        _Session._tool_started = None

    log.info("<<< %s  OK", name)
    return text
