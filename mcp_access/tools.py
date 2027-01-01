"""
MCP Tool definitions (73 tools) and schema utilities.
"""

import mcp.types as types

TOOLS = [
    types.Tool(
        name="access_list_objects",
        description="Lists database objects by type (table, module, form, report, query, macro, all). System tables (MSys*, ~*) are filtered out. Macros are fully supported as a regular object_type — combine with access_get_code / access_set_code / access_run_macro for end-to-end macro workflows.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {
                    "type": "string",
                    "enum": ["all", "table", "module", "form", "report", "query", "macro"],
                    "default": "all",
                },
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_get_code",
        description=(
            "Reads code/definition of an Access object. "
            "Modules: .bas code. Forms/reports: internal format (props + VBA). "
            "Macros: SaveAsText XML-like representation (Action/RunCommand blocks); pair with access_set_code to round-trip. "
            "Queries: SQL + DAO properties. "
            "For reading specific VBA procedures, prefer access_vbe_get_proc (faster, smaller output)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report", "query", "macro"]},
                "object_name": {"type": "string", "description": "Object name"},
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    types.Tool(
        name="access_set_code",
        description=(
            "Imports code into the database. Overwrites if exists, creates if not. "
            "Call access_get_code first to read the original. "
            "For forms/reports: supports CodeBehindForm/CodeBehindReport (VBA is injected via VBE). "
            "For object_type='macro': accepts the SaveAsText representation (round-trip with access_get_code). "
            "For object_type='class_module': creates a VBA class module "
            "(adds VERSION 1.0 CLASS header automatically if missing). "
            "Automatic backup and restore on import failure."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "class_module", "form", "report", "query", "macro"]},
                "object_name": {"type": "string", "description": "Object name"},
                "code": {"type": "string", "description": "Full object content"},
            },
            "required": ["db_path", "object_type", "object_name", "code"],
        },
    ),
    types.Tool(
        name="access_execute_sql",
        description=(
            "Executes SQL via DAO. SELECT returns JSON rows (default limit: 500). "
            "INSERT/UPDATE return affected_rows. "
            "DELETE/DROP/ALTER require confirm_destructive=true."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "sql": {"type": "string", "description": "SQL statement"},
                "limit": {"type": "integer", "default": 500,
                          "description": "Max rows for SELECT (default: 500, max: 10000)"},
                "confirm_destructive": {
                    "type": "boolean", "default": False,
                    "description": "Required for DELETE/DROP/TRUNCATE/ALTER",
                },
            },
            "required": ["db_path", "sql"],
        },
    ),
    types.Tool(
        name="access_table_info",
        description="Table structure via DAO: fields, types, size, required, record_count, is_linked.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
            },
            "required": ["db_path", "table_name"],
        },
    ),
    types.Tool(
        name="access_export_structure",
        description=(
            "Generates Markdown with database structure: modules with signatures, forms, reports, queries, macros. "
            "Writes to disk and returns the content."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "output_path": {"type": "string", "description": "Output .md path (default: db_structure.md next to the DB)"},
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_close",
        description=(
            "Releases the MCP COM session. Leaves user-owned Access instances "
            "and their databases open; quits only an instance created by MCP."
        ),
        inputSchema={
            "type": "object",
            "properties": {},
            "required": [],
        },
    ),
    # -- VBE line-level tools ------------------------------------------------
    types.Tool(
        name="access_vbe_get_lines",
        description="Reads a range of lines from a VBA module via VBE COM. Provide either count or end_line (not both).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "start_line":  {"type": "integer", "description": "First line (1-based)"},
                "count":       {"type": "integer", "description": "Number of lines to read"},
                "end_line":    {"type": "integer", "description": "Last line (1-based, alternative to count)"},
            },
            "required": ["db_path", "object_type", "object_name", "start_line"],
        },
    ),
    types.Tool(
        name="access_vbe_get_proc",
        description=(
            "Code of a VBA procedure by name. Returns start_line, body_line, count, code. "
            "start_line = VBE proc start, which INCLUDES the blank separator / comment "
            "lines above the proc (use it for whole-proc operations). "
            "body_line = the Sub/Function/Property declaration line itself (use it for "
            "line-range edits of the body)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "proc_name":   {"type": "string", "description": "Sub/Function/Property name"},
            },
            "required": ["db_path", "object_type", "object_name", "proc_name"],
        },
    ),
    types.Tool(
        name="access_vbe_module_info",
        description=(
            "Index of procedures in a VBA module: total_lines, procs [{name, start_line, "
            "body_line, count}]. start_line = VBE proc start (INCLUDES preceding blank/"
            "comment lines); body_line = the Sub/Function/Property declaration line."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    types.Tool(
        name="access_vbe_replace_lines",
        description=(
            "Replaces lines in a VBA module via VBE. "
            "count=0: insertion. new_code='': deletion. Validates bounds automatically. "
            "Pass new code as new_code (a string) OR new_lines (a list of strings, "
            "joined with newlines — '' entries become blank lines). "
            "Batch mode: pass 'operations' (list of {start_line, count, new_code|new_lines}) "
            "to execute multiple operations in 1 call (auto-sorted bottom-to-top)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "start_line":  {"type": "integer", "description": "First line (1-based). Ignored if operations present."},
                "count":       {"type": "integer", "description": "Lines to delete (0 = insert). Ignored if operations present."},
                "new_code":    {"type": "string",  "description": "New code ('' = delete). Ignored if operations present."},
                "new_lines":   {"type": "array", "items": {"type": "string"},
                                "description": "Alias for new_code as a list of lines (joined with '\\n'; '' = blank line). Ignored if operations present."},
                "operations":  {
                    "type": "array",
                    "description": "Batch mode: list of operations. Each: {start_line, count, new_code|new_lines}. Auto-sorted bottom-to-top.",
                    "items": {
                        "type": "object",
                        "properties": {
                            "start_line": {"type": "integer"},
                            "count": {"type": "integer"},
                            "new_code": {"type": "string"},
                            "new_lines": {"type": "array", "items": {"type": "string"}},
                        },
                        "required": ["start_line", "count"],
                    },
                },
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    types.Tool(
        name="access_vbe_find",
        description=(
            "Searches for text or regex in ONE specific VBA module. Returns matches [{line, content, proc}]. "
            "Each match includes 'proc' (procedure name). "
            "Optional: proc_name to limit search to a single procedure. "
            "When the matched line belongs to a statement continued with ' _', the match also "
            "carries statement_line, end_line and content_full (the whole statement joined, "
            "trailing comments removed) — 'content' alone is only the matched PHYSICAL line, so "
            "read content_full before judging a wrapped statement (an API Declare's return type "
            "lives on its last continuation line). "
            "To search ALL modules/forms/reports at once, use access_vbe_search_all instead."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "search_text": {"type": "string", "description": "Text or regex pattern to search"},
                "match_case":  {"type": "boolean", "default": False},
                "use_regex": {"type": "boolean", "default": False,
                              "description": "true = interpret search_text as regex"},
                "proc_name": {"type": "string",
                              "description": "Optional: limit search to this procedure"},
            },
            "required": ["db_path", "object_type", "object_name", "search_text"],
        },
    ),
    types.Tool(
        name="access_vbe_search_all",
        description=(
            "Searches for text or regex in ALL VBA modules (modules, forms, reports) in the database. "
            "When a matched line belongs to a statement continued with ' _', the match also carries "
            "statement_line, end_line and content_full (the whole statement joined, trailing comments "
            "removed) — 'content' alone is only the matched PHYSICAL line, so read content_full before "
            "judging a wrapped statement (an API Declare's return type lives on its last continuation line)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "search_text": {"type": "string", "description": "Text or regex pattern to search"},
                "match_case":  {"type": "boolean", "default": False},
                "max_results": {"type": "integer", "default": 100,
                                "description": "Max total matches (default: 100)"},
                "use_regex": {"type": "boolean", "default": False,
                              "description": "true = interpret search_text as regex"},
                "context_lines": {"type": "integer", "default": 0,
                                  "description": (
                                      "0-10 lines of surrounding code per match, returned as "
                                      "context: {before, after}. Saves a follow-up read."
                                  )},
            },
            "required": ["db_path", "search_text"],
        },
    ),
    types.Tool(
        name="access_search_queries",
        description="Searches for text or regex in the SQL of ALL queries. Returns [{query_name, sql}].",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "search_text": {"type": "string", "description": "Text or regex pattern to search in SQL"},
                "match_case": {"type": "boolean", "default": False},
                "max_results": {"type": "integer", "default": 100,
                                "description": "Max queries to return (default: 100)"},
                "use_regex": {"type": "boolean", "default": False,
                              "description": "true = interpret search_text as regex"},
            },
            "required": ["db_path", "search_text"],
        },
    ),
    types.Tool(
        name="access_vbe_replace_proc",
        description=(
            "Replaces an entire VBA procedure by name (boundaries found via VBE). "
            "Preserves the blank separator line above the proc. "
            "new_code='' DELETES the proc (and its leading blank separator) — this is "
            "the supported way to delete a procedure."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "proc_name":   {"type": "string", "description": "Sub/Function/Property name"},
                "new_code":    {"type": "string", "description": "New code ('' = delete)"},
            },
            "required": ["db_path", "object_type", "object_name", "proc_name", "new_code"],
        },
    ),
    types.Tool(
        name="access_vbe_patch_proc",
        description=(
            "Surgical find/replace WITHIN a VBA procedure. "
            "More efficient than replace_proc when only a few lines change "
            "in a large proc. patches: [{find, replace}]. "
            "ATOMIC BY DEFAULT (atomic=true): if any patch fails to match, "
            "nothing is written and you must re-send the WHOLE batch. "
            "Anchors are matched case-insensitively by default (match_case=false), "
            "because VBA is case-insensitive and the VBE rewrites casing on its own. "
            "proc_name='(Declarations)' targets the module declarations section."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "proc_name": {"type": "string", "description": "Sub/Function/Property name, or '(Declarations)'"},
                "patches": {
                    "type": "array",
                    "description": "List of find/replace to apply within the proc",
                    "items": {
                        "type": "object",
                        "properties": {
                            "find": {"type": "string", "description": "Text to find (literal, first occurrence)"},
                            "replace": {"type": "string", "description": "Replacement text ('' = delete)"},
                        },
                        "required": ["find"],
                    },
                },
                "atomic": {
                    "type": "boolean",
                    "default": True,
                    "description": (
                        "DEFAULT TRUE. All-or-nothing: if any patch fails, the module "
                        "is left byte-for-byte unchanged. Set false for the old "
                        "best-effort behaviour (partial writes)."
                    ),
                },
                "require_unique": {
                    "type": "boolean",
                    "default": False,
                    "description": (
                        "Reject (do not apply) any patch whose find text matches more "
                        "than once, reporting the matching line numbers."
                    ),
                },
                "match_case": {
                    "type": "boolean",
                    "default": False,
                    "description": (
                        "DEFAULT FALSE (case-insensitive anchors). Set true to require "
                        "an exact-case match."
                    ),
                },
            },
            "required": ["db_path", "object_type", "object_name", "proc_name", "patches"],
        },
    ),
    types.Tool(
        name="access_vbe_check_syntax",
        description=(
            "Static structural check of the ALREADY OPEN VBA project — the safe "
            "alternative to access_compile_vba, which decompiles first and can "
            "discard unsaved VBA. Detects unbalanced If/For/Do/While/Select/With/"
            "Type/Enum blocks, code outside a procedure and misplaced Option "
            "statements. It is NOT a compiler: it does not resolve identifiers, "
            "types or references, so ok=true does not prove the project compiles."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {
                    "type": "string",
                    "enum": ["module", "form", "report"],
                    "description": "Optional — limit the check to one object",
                },
                "object_name": {
                    "type": "string",
                    "description": "Optional — object name (requires object_type)",
                },
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_vbe_append",
        description="Appends code to the end of a VBA module.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report"]},
                "object_name": {"type": "string", "description": "Object name"},
                "code":    {"type": "string", "description": "Code to append"},
            },
            "required": ["db_path", "object_type", "object_name", "code"],
        },
    ),
    # -- Control-level tools -------------------------------------------------
    types.Tool(
        name="access_list_controls",
        description=(
            "Lists controls of a form/report with name, type, caption, control_source, position. "
            "Long property values that Access splits across several quoted lines in the export "
            "are returned joined, so control_source/caption are always the WHOLE value. "
            "Use `fields` to keep only the keys you need (e.g. [\"name\",\"control_source\"]) — "
            "a 60-control form is mostly geometry. For a property this tool does not return, "
            "read the control's raw_block with access_get_control."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "fields": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": (
                        "Optional subset of keys per control: name, control_type, type_name, "
                        "caption, control_source, left, top, width, height, visible, "
                        "start_line, end_line, parent, format_conditions, caption_text, "
                        "control_source_text. 'name' is always included."
                    ),
                },
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    types.Tool(
        name="access_get_control",
        description=(
            "Full definition (Begin...End) of a control by name. `raw_block` is the "
            "UNABRIDGED definition exactly as Access exports it — go here when you need a "
            "property access_list_controls does not return (OnClick, StatusBarText, Format, "
            "ConditionalFormat...). Note that inside raw_block a long value is still split "
            "across quoted continuation lines, the way Access wrote it."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "control_name": {"type": "string", "description": "Control name"},
            },
            "required": ["db_path", "object_type", "object_name", "control_name"],
        },
    ),
    types.Tool(
        name="access_search_controls",
        description=(
            "Searches text or regex in the control properties of every form/report "
            "(ControlSource, RowSource, DefaultValue, ValidationRule, SourceObject, "
            "LinkChild/MasterFields, NavigationTargetName, NavigationWhereClause, Caption, Filter, OrderBy, Tag by default; "
            "properties=[\"all\"] searches every property of the block, e.g. OnClick or "
            "StatusBarText). Values split across continuation lines in the export are joined "
            "BEFORE matching, so a term that falls across the split is still found. "
            "Each hit carries the owning control, the property, the full value and the line "
            "in the export (use access_get_code to read around it). Form/report-level "
            "properties come back with control='' and scope='form'."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "search_text": {"type": "string", "description": "Text or regex pattern to search"},
                "match_case": {"type": "boolean", "default": False},
                "max_results": {"type": "integer", "default": 100,
                                "description": "Max total matches (default: 100)"},
                "use_regex": {"type": "boolean", "default": False,
                              "description": "true = interpret search_text as regex"},
                "object_type": {"type": "string", "enum": ["form", "report", "all"],
                                "default": "all"},
                "properties": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": (
                        "Property names to search. Default: the extended control set. "
                        "[\"all\"] = every property found in the export."
                    ),
                },
            },
            "required": ["db_path", "search_text"],
        },
    ),
    types.Tool(
        name="access_create_control",
        description=(
            "Creates a control on a form/report via COM. "
            "control_type: name or number (e.g.: 119=acCustomControl for ActiveX, 128=acWebBrowser native). "
            "Special props (case-insensitive): section (0=Detail,1=Header,2=Footer,3=PageHeader,4=PageFooter "
            "or name: 'detail','header','footer','reportheader','pageheader'...), "
            "parent (name of TabControl Page or OptionGroup), column_name, left, top, width, height. "
            "Pass parent='myTabPage' to drop the control inside a TabControl Page. "
            "Use control_name to rename the control after creation (or 'Name' in props). "
            "Other props that setattr() refuses are retried via the COM Properties collection "
            "before being recorded in property_errors. "
            "For ActiveX (type 119), use class_name with the ProgID (e.g.: 'Shell.Explorer.2')."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "control_type": {"type": "string", "description": "'CommandButton', 'TextBox', 'Label', 'CustomControl'(119), 'WebBrowser'(128)... or number"},
                "control_name": {
                    "type": "string",
                    "description": "Optional. Rename the auto-generated control (Command1/Text2/...) to this. Equivalent to passing 'Name' inside props (props takes precedence if both given).",
                },
                "props": {
                    "type": "object",
                    "description": "Properties: section, parent, column_name, left, top, width, height (all case-insensitive), plus any COM property: Name, Caption, ControlSource, FontWeight, etc.",
                    "additionalProperties": True,
                },
                "class_name": {
                    "type": "string",
                    "description": "ProgID for ActiveX (type 119). E.g.: 'Shell.Explorer.2', 'MSCAL.Calendar.7'. Initializes the OLE control.",
                },
                "skip_lint": {
                    "type": "boolean",
                    "description": "Suppress the embedded UI lint of the affected object (default false). Only for bulk programmatic edits.",
                },
                "snap_to_grid": {
                    "type": "boolean",
                    "description": "Round left/top/width/height to the 60-twip design grid (default false). Values of -1 (auto) are left untouched.",
                },
                "full_lint": {
                    "type": "boolean",
                    "description": "Return the whole-form lint instead of only the new control's violations (default false).",
                },
            },
            "required": ["db_path", "object_type", "object_name", "control_type", "props"],
        },
    ),
    types.Tool(
        name="access_delete_control",
        description="Deletes a control from a form/report via COM.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "control_name": {"type": "string", "description": "Control name"},
            },
            "required": ["db_path", "object_type", "object_name", "control_name"],
        },
    ),
    types.Tool(
        name="access_export_text",
        description="Exports form/report/module as text (SaveAsText). Does NOT open in Design view — does not recalculate positions. File is UTF-16 LE.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report", "module", "query", "macro"]},
                "object_name": {"type": "string", "description": "Object name"},
                "output_path": {"type": "string", "description": "Output file path (.txt)"},
            },
            "required": ["db_path", "object_type", "object_name", "output_path"],
        },
    ),
    types.Tool(
        name="access_import_text",
        description="Imports form/report/module from text (LoadFromText). REPLACES if exists. Does NOT open in Design view — does not recalculate positions. For forms/reports with CodeBehindForm: separates VBA automatically and injects via VBE (same as access_set_code).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report", "module", "query", "macro"]},
                "object_name": {"type": "string", "description": "Object name"},
                "input_path": {"type": "string", "description": "Input text file path (.txt) in UTF-16 LE format"},
            },
            "required": ["db_path", "object_type", "object_name", "input_path"],
        },
    ),
    types.Tool(
        name="access_set_control_props",
        description="Modifies properties of a control via COM. Numeric/boolean values are converted automatically.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "control_name": {"type": "string", "description": "Control name"},
                "props": {
                    "type": "object",
                    "description": "Properties to modify: {Caption: 'X', Left: 1000, Visible: true, ...}",
                    "additionalProperties": True,
                },
                "skip_lint": {
                    "type": "boolean",
                    "description": "Suppress the embedded UI lint of the affected object (default false). Only for bulk programmatic edits.",
                },
                "snap_to_grid": {
                    "type": "boolean",
                    "description": "Round any Left/Top/Width/Height in props to the 60-twip design grid (default false).",
                },
                "full_lint": {
                    "type": "boolean",
                    "description": "Return the whole-form lint instead of only this control's violations (default false).",
                },
            },
            "required": ["db_path", "object_type", "object_name", "control_name", "props"],
        },
    ),
    types.Tool(
        name="access_set_form_property",
        description=(
            "Sets form/report-level properties (RecordSource, Caption, DefaultView, HasModule, etc.) "
            "via COM in Design view. Pass 'section' to set properties of a section instead "
            "(BackColor, Height, Visible, ...)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "props": {
                    "type": "object",
                    "description": "Properties to modify: {RecordSource: 'Table', Caption: 'Title', HasModule: true, ...}",
                    "additionalProperties": True,
                },
                "section": {
                    "type": "string",
                    "description": (
                        "Optional. Apply props to this section instead of the form/report: "
                        "number 0-24 or name ('Detail', 'FormHeader'/'ReportHeader', "
                        "'FormFooter'/'ReportFooter', 'PageHeader', 'PageFooter', "
                        "'GroupLevel1Header', ...)."
                    ),
                },
            },
            "required": ["db_path", "object_type", "object_name", "props"],
        },
    ),
    # -- Database properties -------------------------------------------------
    types.Tool(
        name="access_get_db_property",
        description="Reads a database property (CurrentDb.Properties) or Access option (GetOption).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "name": {"type": "string", "description": "Property name (e.g.: AppTitle, StartupForm, AllowBypassKey)"},
            },
            "required": ["db_path", "name"],
        },
    ),
    types.Tool(
        name="access_set_db_property",
        description="Sets a database property or Access option. Creates the property if it does not exist.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "name": {"type": "string", "description": "Property name"},
                "value": {"description": "Value (string, number or boolean)"},
                "prop_type": {"type": "integer", "description": "DAO type for CreateProperty (1=Boolean, 4=Long, 10=Text). Auto-detected if omitted"},
            },
            "required": ["db_path", "name", "value"],
        },
    ),
    # -- Linked tables -------------------------------------------------------
    types.Tool(
        name="access_list_linked_tables",
        description=(
            "Lists linked tables with source_table, connect_string, is_odbc. "
            "name='X' returns only that table (exact, case-insensitive); "
            "names_only=true gives a light listing without connect strings "
            "(use it when there are hundreds of links and the full dump overflows); "
            "mask_password=true masks PWD=... in the returned connect strings."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "name": {"type": "string", "description": "If set, return only this linked table (exact match, case-insensitive)"},
                "names_only": {"type": "boolean", "default": False, "description": "Omit connect strings (light listing)"},
                "mask_password": {"type": "boolean", "default": False, "description": "Mask PWD=... in connect strings"},
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_relink_table",
        description=(
            "Changes the connect string of a linked table and refreshes. "
            "relink_all=true updates all tables with the same original connection. "
            "refresh=true re-reads the schema using the table's OWN connect string "
            "(no new_connect needed, password never dumped) — use after an ALTER TABLE on the server. "
            "Note: LoginTimeout=8 is injected into new_connect so a bad string fails fast instead of "
            "hanging on a modal login dialog, so the returned new_connect differs from the one you sent."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Linked table name"},
                "new_connect": {"type": "string", "description": "New connection string (not needed when refresh=true)"},
                "relink_all": {"type": "boolean", "default": False, "description": "true = relink all tables with the same original connection"},
                "refresh": {"type": "boolean", "default": False, "description": "true = refresh schema using the table's own connect string (ignores new_connect)"},
            },
            "required": ["db_path", "table_name"],
        },
    ),
    # -- Relationships -------------------------------------------------------
    types.Tool(
        name="access_list_relationships",
        description="Lists relationships between tables: name, tables, fields, cascade flags.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_create_relationship",
        description="Creates a relationship between two tables. attributes: 256=cascade update, 4096=cascade delete (combinable with OR).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "name": {"type": "string", "description": "Relationship name"},
                "table": {"type": "string", "description": "Primary table (one side)"},
                "foreign_table": {"type": "string", "description": "Foreign table (many side)"},
                "fields": {
                    "type": "array",
                    "description": "[{local: 'ID', foreign: 'FK_ID'}, ...]",
                    "items": {
                        "type": "object",
                        "properties": {"local": {"type": "string"}, "foreign": {"type": "string"}},
                        "required": ["local", "foreign"],
                    },
                },
                "attributes": {"type": "integer", "default": 0, "description": "Bitmask: 256=cascade update, 4096=cascade delete"},
            },
            "required": ["db_path", "name", "table", "foreign_table", "fields"],
        },
    ),
    # -- VBA References ------------------------------------------------------
    types.Tool(
        name="access_list_references",
        description="Lists VBA references: name, GUID, path, is_broken, built_in.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_manage_reference",
        description="Adds (add) or removes (remove) a VBA reference. add: requires guid or path. remove: requires name.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "action": {"type": "string", "enum": ["add", "remove"]},
                "name": {"type": "string", "description": "[remove] Reference name"},
                "path": {"type": "string", "description": "[add] Path to .dll/.tlb/.olb"},
                "guid": {"type": "string", "description": "[add] Type library GUID"},
                "major": {"type": "integer", "default": 0, "description": "[add+guid] Major version"},
                "minor": {"type": "integer", "default": 0, "description": "[add+guid] Minor version"},
            },
            "required": ["db_path", "action"],
        },
    ),
    # -- Compact & Repair ----------------------------------------------------
    types.Tool(
        name="access_compact_repair",
        description="Compacts and repairs the database. Closes, compacts to temp, replaces original and reopens. Returns sizes.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_decompile_compact",
        description=(
            "Removes orphan VBA p-code via /decompile, recompiles and compacts. "
            "Typical reduction 60-70% on heavily edited front-end files. "
            "Use when the .accdb exceeds 30-40 MB without having local tables with data. "
            "The result has compiled=false if the VBA code does not compile."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
            },
            "required": ["db_path"],
        },
    ),
    # -- Query management ----------------------------------------------------
    types.Tool(
        name="access_manage_query",
        description=(
            "Manages QueryDefs: create, modify, delete (requires confirm=true), rename, get_sql. "
            "create/modify require sql."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "action": {"type": "string", "enum": ["create", "modify", "delete", "rename", "get_sql"]},
                "query_name": {"type": "string", "description": "Query name"},
                "sql": {"type": "string", "description": "[create/modify] Query SQL"},
                "new_name": {"type": "string", "description": "[rename] New name"},
                "confirm": {"type": "boolean", "default": False, "description": "[delete] Confirm deletion"},
            },
            "required": ["db_path", "action", "query_name"],
        },
    ),
    # -- Indexes -------------------------------------------------------------
    types.Tool(
        name="access_list_indexes",
        description="Lists indexes of a table: name, fields, primary, unique, foreign.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
            },
            "required": ["db_path", "table_name"],
        },
    ),
    types.Tool(
        name="access_manage_index",
        description="Creates or deletes an index. create requires fields [{name, order?}]. primary/unique optional.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
                "action": {"type": "string", "enum": ["create", "delete"]},
                "index_name": {"type": "string", "description": "Index name"},
                "fields": {
                    "type": "array", "description": "[create] [{name: 'Field', order: 'asc'|'desc'}]",
                    "items": {
                        "type": "object",
                        "properties": {"name": {"type": "string"}, "order": {"type": "string", "default": "asc"}},
                        "required": ["name"],
                    },
                },
                "primary": {"type": "boolean", "default": False},
                "unique": {"type": "boolean", "default": False},
            },
            "required": ["db_path", "table_name", "action", "index_name"],
        },
    ),
    # -- Compile VBA ---------------------------------------------------------
    types.Tool(
        name="access_compile_vba",
        description="Compiles and saves all VBA modules. A dialog watchdog always runs and dismisses any error MsgBox; the watchdog is given `timeout` seconds (default 2) of grace after the compile call returns before being stopped.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "timeout": {"type": "integer", "description": "Seconds to keep the dialog watchdog alive after triggering compile (default 2). Increase if compile errors surface late on slow machines.", "default": 2},
            },
            "required": ["db_path"],
        },
    ),
    # -- Run macro -----------------------------------------------------------
    types.Tool(
        name="access_run_macro",
        description="Executes an Access macro by name.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "macro_name": {"type": "string", "description": "Macro name"},
            },
            "required": ["db_path", "macro_name"],
        },
    ),
    # -- Output report -------------------------------------------------------
    types.Tool(
        name="access_output_report",
        description=(
            "Exports a report to PDF, XLSX, RTF or TXT. output_path "
            "auto-generated if omitted. Refuses to overwrite an existing "
            "file unless overwrite=true."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "report_name": {"type": "string", "description": "Report name"},
                "output_path": {"type": "string", "description": "Output path (auto if omitted)"},
                "format": {"type": "string", "default": "pdf", "description": "pdf, xlsx, rtf, txt"},
                "overwrite": {
                    "type": "boolean", "default": False,
                    "description": "Replace existing file. Default false — prevents accidental clobber.",
                },
            },
            "required": ["db_path", "report_name"],
        },
    ),
    # -- Transfer data -------------------------------------------------------
    types.Tool(
        name="access_transfer_data",
        description=(
            "Import/export data between Access and Excel/CSV. "
            "file_type: xlsx or csv. range only for Excel, spec_name only for CSV."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "action": {"type": "string", "enum": ["import", "export"]},
                "file_path": {"type": "string", "description": "Path to Excel/CSV file"},
                "table_name": {"type": "string", "description": "Access table name"},
                "has_headers": {"type": "boolean", "default": True},
                "file_type": {"type": "string", "default": "xlsx", "description": "xlsx or csv"},
                "range": {"type": "string", "description": "[xlsx] Range e.g.: Sheet1!A1:D100"},
                "spec_name": {"type": "string", "description": "[csv] Import/Export spec saved in Access"},
            },
            "required": ["db_path", "action", "file_path", "table_name"],
        },
    ),
    # -- Field properties ----------------------------------------------------
    types.Tool(
        name="access_get_field_properties",
        description="Reads all properties of a field: DefaultValue, ValidationRule, Description, Format, etc.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
                "field_name": {"type": "string", "description": "Field name"},
            },
            "required": ["db_path", "table_name", "field_name"],
        },
    ),
    types.Tool(
        name="access_set_field_property",
        description="Sets a field property. Creates the property if it does not exist.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
                "field_name": {"type": "string", "description": "Field name"},
                "property_name": {"type": "string", "description": "Property name (e.g.: Description, DefaultValue)"},
                "value": {"description": "Value (string, number or boolean)"},
            },
            "required": ["db_path", "table_name", "field_name", "property_name", "value"],
        },
    ),
    # -- Startup options -----------------------------------------------------
    types.Tool(
        name="access_list_startup_options",
        description="Lists the 14 common startup options with their current values.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
            },
            "required": ["db_path"],
        },
    ),
    # -- Create database -----------------------------------------------------
    types.Tool(
        name="access_create_database",
        description="Creates an empty Access database (.accdb). Error if the file already exists.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path for the new .accdb"},
            },
            "required": ["db_path"],
        },
    ),
    # -- Create table via DAO ------------------------------------------------
    types.Tool(
        name="access_create_table",
        description=(
            "Creates an Access table via DAO with full support: types, defaults, "
            "descriptions and primary key — all in a single call. "
            "More robust than CREATE TABLE via SQL, which does not support DEFAULT or YESNO in Jet DDL. "
            "Each field accepts: name, type, size, required, primary_key, default, description. "
            "Valid types: autonumber, long, integer, short, byte, text, memo, currency, "
            "double, single, datetime, boolean/yesno/bit, guid, ole, bigint."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
                "fields": {
                    "type": "array",
                    "description": "List of fields [{name, type, size?, required?, primary_key?, default?, description?}]",
                    "items": {
                        "type": "object",
                        "properties": {
                            "name": {"type": "string"},
                            "type": {"type": "string", "default": "text"},
                            "size": {"type": "integer"},
                            "required": {"type": "boolean", "default": False},
                            "primary_key": {"type": "boolean", "default": False},
                            "default": {"description": "Default value (string, number or boolean)"},
                            "description": {"type": "string"},
                        },
                        "required": ["name"],
                    },
                },
            },
            "required": ["db_path", "table_name", "fields"],
        },
    ),
    # -- Alter table via DAO -------------------------------------------------
    types.Tool(
        name="access_alter_table",
        description=(
            "Modifies the structure of an Access table via DAO. "
            "Actions: add_field (with type, size, default, description), "
            "delete_field (requires confirm=true), rename_field. "
            "More robust than ALTER TABLE via SQL in Jet."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "table_name": {"type": "string", "description": "Table name"},
                "action": {"type": "string", "enum": ["add_field", "delete_field", "rename_field"]},
                "field_name": {"type": "string", "description": "Field name"},
                "new_name": {"type": "string", "description": "[rename_field] New name"},
                "field_type": {"type": "string", "default": "text", "description": "[add_field] Field type"},
                "size": {"type": "integer", "description": "[add_field] Size for Text"},
                "required": {"type": "boolean", "default": False},
                "default": {"description": "[add_field] Default value"},
                "description": {"type": "string", "description": "[add_field] Field description"},
                "confirm": {"type": "boolean", "default": False, "description": "[delete_field] Confirm deletion"},
            },
            "required": ["db_path", "table_name", "action", "field_name"],
        },
    ),
    # -- Create form ---------------------------------------------------------
    types.Tool(
        name="access_create_form",
        description=(
            "Creates a new form in the database. Avoids the 'Save As' MsgBox that blocks COM "
            "when using CreateForm() directly. Optional has_header (header/footer section), "
            "record_source (bind to table/query) and default_view (0=Single, 1=Continuous, "
            "2=Datasheet, 3=PivotTable, 4=PivotChart, 5=Split, 6=Split datasheet)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "form_name": {"type": "string", "description": "Name of the form to create"},
                "has_header": {"type": "boolean", "default": False, "description": "Create with form header/footer. If the database's template form has one, the new form gets it either way; the result says what the form really has"},
                "record_source": {"type": "string", "description": "Optional: table/query name to bind the form to (sets RecordSource)"},
                "default_view": {"type": "integer", "description": "Optional initial view: 0=Single, 1=Continuous, 2=Datasheet, 3=PivotTable, 4=PivotChart, 5=Split, 6=Split datasheet"},
            },
            "required": ["db_path", "form_name"],
        },
    ),
    # -- Create report, group levels, headers/footers -----------------------
    types.Tool(
        name="access_create_report",
        description=(
            "Creates an empty report. Returns the sections and group levels it really has: "
            "a blank report has a page header/footer, and the database's template report, if "
            "there is one, can have anything. Next: access_create_group_level to group or "
            "sort, and access_create_control to add fields."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "report_name": {"type": "string", "description": "Name of the report to create"},
                "record_source": {"type": "string", "description": "Optional: table/query name or SQL to bind the report to"},
                "report_header": {"type": "boolean", "description": "With or without report header/footer. Omit to leave as created"},
                "page_header": {"type": "boolean", "description": "With or without page header/footer. Omit to leave as created"},
            },
            "required": ["db_path", "report_name"],
        },
    ),
    types.Tool(
        name="access_create_group_level",
        description=(
            "Groups or sorts a report, after its existing group levels (up to 10). Without "
            "header and footer it only sorts. They can't be added to the level later. Returns "
            "header_section / footer_section: the section numbers for access_create_control."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "report_name": {"type": "string", "description": "Report name"},
                "expression": {"type": "string", "description": "Field name, or an expression starting with =, such as =Year([OrderDate])"},
                "header": {"type": "boolean", "default": False, "description": "Add a group header section"},
                "footer": {"type": "boolean", "default": False, "description": "Add a group footer section"},
                "sort_order": {"type": "string", "enum": ["asc", "desc"], "description": "Default asc"},
                "group_on": {"type": "string",
                             "enum": ["each_value", "prefix_characters", "year", "quarter", "month",
                                      "week", "day", "hour", "minute", "interval"],
                             "description": "Default each_value"},
                "group_interval": {"type": "integer", "description": "Size of the interval, or number of prefix characters. Default 1"},
                "keep_together": {"type": "string", "enum": ["no", "whole_group", "with_first_detail"],
                                  "description": "Keep the group on one page. Default no"},
            },
            "required": ["db_path", "report_name", "expression"],
        },
    ),
    types.Tool(
        name="access_set_header_footer",
        description=(
            "Turns a header/footer pair of an existing form or report on or off. Header and "
            "footer always go together. Turning a pair off deletes the controls in it: "
            "confirm=true is required if there are any. Returns the sections the object has."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "header_footer": {"type": "boolean", "description": "Form header/footer or report header/footer. Omit to leave as is"},
                "page_header_footer": {"type": "boolean", "description": "Page header/footer. Omit to leave as is"},
                "confirm": {"type": "boolean", "default": False, "description": "Required to delete the controls in a pair that is turned off"},
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    # -- Build form (auto-layout) -------------------------------------------
    types.Tool(
        name="access_build_form",
        description=(
            "Builds a complete, well-laid-out form from a DECLARATIVE spec — the "
            "preferred way to create data-entry forms. You describe WHAT goes on the "
            "form (a title, an ordered list of fields, a row of action buttons, "
            "single or two-column); the tool computes every Left/Top/Width/Height from "
            "a canonical 60-twip grid, applies a WCAG-safe palette (or a curated "
            "design direction via theme=despacho|panel|archivo), assigns a sane tab "
            "order and sizes the form and its header/footer sections. You never pick a "
            "coordinate. Use this instead of many access_create_control calls; fine-tune "
            "afterwards with access_set_control_props if needed. See access_tips('layout') "
            "for the numbers and access_tips('design') for the directions."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "form_name": {"type": "string", "description": "Name of the form to create"},
                "record_source": {"type": "string", "description": "Optional table/query to bind the form to. Fields with a matching name get a ControlSource."},
                "title": {"type": "string", "description": "Optional. Adds a form-header band with this caption (bold dark title, readable on the themed header) and sets the form Caption."},
                "fields": {
                    "type": "array",
                    "description": "Ordered fields. Each item is a string (bound textbox) OR an object: {field, label, control(textbox|memo|combobox|listbox|checkbox|date), name, control_source, row_source, width_units (single-column only), height, props}.",
                    "items": {"type": ["string", "object"], "additionalProperties": True},
                },
                "actions": {
                    "type": "array",
                    "description": "Footer buttons. Each item is a string (caption) OR an object {caption, name, on_click, props}.",
                    "items": {"type": ["string", "object"], "additionalProperties": True},
                },
                "layout": {
                    "type": "string",
                    "enum": ["single", "two-column"],
                    "default": "single",
                    "description": "single = one label+field per row; two-column = two pairs per row (width_units ignored).",
                },
                "default_view": {"type": "integer", "description": "Optional initial view: 0=Single, 1=Continuous, 2=Datasheet, ..."},
                "theme": {
                    "type": "string",
                    "enum": ["light", "plain", "polish", "flat",
                             "despacho", "panel", "archivo"],
                    "default": "light",
                    "description": (
                        "Visual style. Basics: light = palette+fonts on the default "
                        "look; plain = geometry only; polish = Segoe UI + more air + "
                        "chrome off; flat = accent band + card + grey canvas. "
                        "Curated DESIGN DIRECTIONS (coherent typeface + type scale + "
                        "WCAG-verified palette + density, all with an accent header "
                        "band): despacho (serif Constantia title on warm paper), "
                        "panel (Segoe UI Semibold, white card on a cool canvas), "
                        "archivo (serif Cambria title, warm editorial, spacious). "
                        "See access_tips('design') for the full guide."
                    ),
                },
                "overwrite": {"type": "boolean", "default": False, "description": "Delete an existing form of the same name first. Without it, an existing name is an error"},
                "skip_lint": {"type": "boolean", "description": "Suppress the embedded UI lint of the result (default false)."},
            },
            "required": ["db_path", "form_name"],
        },
    ),
    # -- Delete object -------------------------------------------------------
    types.Tool(
        name="access_delete_object",
        description="Deletes an Access object (module, form, report, query, macro). Requires confirm=true.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["module", "form", "report", "query", "macro"]},
                "object_name": {"type": "string", "description": "Name of the object to delete"},
                "confirm": {"type": "boolean", "default": False, "description": "Required true to confirm deletion"},
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    # -- Run VBA -------------------------------------------------------------
    types.Tool(
        name="access_run_vba",
        description="Executes a VBA Sub/Function. Supports 3 syntaxes: 'Module.MySub' (standard module via Application.Run), 'MySub' (same), 'Forms.FormName.Method' (form module via COM — form must be open). Returns result if Function. With timeout, automatically dismisses MsgBox/InputBox if exceeded.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "procedure": {"type": "string", "description": "Procedure name: 'MyModule.MySub', 'MySub', or 'Forms.FormName.Method'"},
                "args": {
                    "type": "array",
                    "description": "Optional arguments (max 30)",
                    "items": {},
                },
                "timeout": {
                    "type": "integer",
                    "description": "Timeout in seconds. If exceeded, automatically dismisses MsgBox/InputBox dialogs and returns error",
                },
            },
            "required": ["db_path", "procedure"],
        },
    ),
    # -- Eval VBA ------------------------------------------------------------
    types.Tool(
        name="access_eval_vba",
        description="Evaluates a VBA/Access expression via Application.Eval. Works with: domain functions (DLookup, DCount...), built-in VBA functions (Date(), Len()...), form properties of OPEN forms (Forms!frmX.Prop), public functions in standard modules. Does NOT work with: class instances (even default/predeclared), variables, Subs. For class instances use access_run_vba with a wrapper function, or this tool will attempt an automatic fallback via a temp VBA module.",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "expression": {
                    "type": "string",
                    "description": "Expression to evaluate (e.g.: 'Forms!frmOrders.Total', 'Date()', 'DLookup(\"Name\",\"Customers\",\"ID=1\")')",
                },
                "timeout": {
                    "type": "integer",
                    "description": "Timeout in seconds. If the expression (or its temp-module fallback) blocks on a MsgBox/InputBox or other modal dialog, it is auto-dismissed and an error is returned -- same behaviour as access_run_vba",
                },
            },
            "required": ["db_path", "expression"],
        },
    ),
    # -- Delete relationship -------------------------------------------------
    types.Tool(
        name="access_delete_relationship",
        description=(
            "Deletes a relationship between tables by name. "
            "Requires confirm=true — this is irreversible."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "name": {"type": "string", "description": "Name of the relationship to delete"},
                "confirm": {
                    "type": "boolean", "default": False,
                    "description": "Must be true to actually delete — safety guard.",
                },
            },
            "required": ["db_path", "name"],
        },
    ),
    # -- Find usages ---------------------------------------------------------
    types.Tool(
        name="access_find_usages",
        description=(
            "Searches for text or regex in VBA, query SQL and control properties "
            "(ControlSource, RecordSource, RowSource, SourceObject, DefaultValue, ValidationRule, "
            "LinkChildFields, LinkMasterFields, NavigationTargetName, NavigationWhereClause). "
            "Returns results grouped: vba_matches, query_matches, control_matches. "
            "A vba_match on a statement continued with ' _' also carries statement_line, "
            "end_line and content_full (the whole statement joined). "
            "Each control_match carries control_name, property, the full (joined) value and "
            "the line in the export. For Caption/Tag/Filter/OrderBy, other properties or a "
            "single form, use access_search_controls instead."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "search_text": {"type": "string", "description": "Text or regex pattern to search"},
                "match_case": {"type": "boolean", "default": False},
                "max_results": {"type": "integer", "default": 200,
                                "description": "Max total matches (default: 200)"},
                "use_regex": {"type": "boolean", "default": False,
                              "description": "true = interpret search_text as regex"},
            },
            "required": ["db_path", "search_text"],
        },
    ),
    # -- Find definition (Go To Definition for VBA symbols) -----------------
    types.Tool(
        name="access_find_definition",
        description=(
            "Go-to-definition for a VBA symbol — the mirror of access_find_usages. "
            "Scans every standard module, form code-behind and report code-behind "
            "for DECLARATIONS of `symbol` and returns where each lives "
            "(object_type, object_name, line, declaration, scope, value if constant). "
            "Detects: const, enum, enum_member, type, type_field, sub, function, "
            "property (Get/Let/Set, incl. Default Property), declare (Win32 API), "
            "and module-level variable. Handles multi-const lines (Const A=1, B=2) "
            "and joins VBA line continuations (` _` at end of line). "
            "Use this when you need the value of a constant/enum member, or the source "
            "of a procedure, before deciding what to edit next. Case-insensitive by default."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "symbol": {
                    "type": "string",
                    "description": "Name to resolve (e.g. 'dbAccess', 'ccRed', 'ProcessInvoices')",
                },
                "kinds": {
                    "type": "array",
                    "items": {
                        "type": "string",
                        "enum": [
                            "const", "enum", "enum_member", "type", "type_field",
                            "sub", "function", "property", "declare", "variable",
                        ],
                    },
                    "description": (
                        "Optional whitelist. Default: all kinds. "
                        "E.g. ['const','enum_member'] to resolve only constant-like names."
                    ),
                },
                "match_case": {
                    "type": "boolean", "default": False,
                    "description": "VBA is case-insensitive, so leave False unless you know otherwise.",
                },
                "scan_types": {
                    "type": "array",
                    "items": {"type": "string", "enum": ["module", "form", "report"]},
                    "description": (
                        "Which object types to scan. Default: all three. "
                        "Pass ['module'] when you know the symbol is a public "
                        "declaration in a standard module — it's much faster "
                        "on large DBs because scanning form/report code-behind "
                        "triggers a Design-view open/close when the VBE cache "
                        "is cold."
                    ),
                },
                "first_only": {
                    "type": "boolean", "default": False,
                    "description": (
                        "Stop after the first match. Useful for unique names "
                        "in big databases."
                    ),
                },
            },
            "required": ["db_path", "symbol"],
        },
    ),
    # -- Batch SQL -----------------------------------------------------------
    types.Tool(
        name="access_execute_batch",
        description=(
            "Executes multiple SQL statements in a single call. "
            "Each statement can be SELECT (returns rows, default limit 100 — adjustable via 'limit') or "
            "INSERT/UPDATE/DELETE (returns affected_rows). "
            "stop_on_error=true stops at first error. "
            "DELETE/DROP/TRUNCATE/ALTER require confirm_destructive=true."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "statements": {
                    "type": "array",
                    "description": "List of SQL statements [{sql: str, label?: str}, ...]",
                    "items": {
                        "type": "object",
                        "properties": {
                            "sql": {"type": "string", "description": "SQL statement"},
                            "label": {"type": "string",
                                      "description": "Optional label to identify the statement"},
                        },
                        "required": ["sql"],
                    },
                },
                "stop_on_error": {
                    "type": "boolean", "default": True,
                    "description": "true = stop at first error (default: true)",
                },
                "confirm_destructive": {
                    "type": "boolean", "default": False,
                    "description": "Required for DELETE/DROP/TRUNCATE/ALTER",
                },
                "limit": {
                    "type": "integer", "default": 100,
                    "description": "Max rows returned per SELECT statement "
                                   "(1-10000, default 100)",
                },
            },
            "required": ["db_path", "statements"],
        },
    ),
    # -- Get form/report property --------------------------------------------
    types.Tool(
        name="access_get_form_property",
        description=(
            "Reads properties of a form or report (RecordSource, Caption, DefaultView, "
            "HasModule, etc.). object_type ('form' or 'report') is required. "
            "If property_names is omitted, returns all readable properties. "
            "Pass 'section' to read a section's properties instead."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "property_names": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "List of properties to read. Omit to read all.",
                },
                "section": {
                    "type": "string",
                    "description": (
                        "Optional. Read this section instead of the form/report: "
                        "number 0-24 or name ('Detail', 'FormHeader', 'PageHeader', ...)."
                    ),
                },
            },
            "required": ["db_path", "object_type", "object_name"],
        },
    ),
    # -- Set multiple controls -----------------------------------------------
    types.Tool(
        name="access_set_multiple_controls",
        description=(
            "Modifies properties of multiple controls on a form/report in a single "
            "operation. Opens in Design view once, applies changes, saves and closes."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "controls": {
                    "type": "array",
                    "description": "List of controls [{name: str, props: {prop: val}}, ...]",
                    "items": {
                        "type": "object",
                        "properties": {
                            "name": {"type": "string", "description": "Control name"},
                            "props": {
                                "type": "object",
                                "additionalProperties": True,
                                "description": "Properties to modify {Caption: 'X', Left: 1000, ...}",
                            },
                        },
                        "required": ["name", "props"],
                    },
                },
                "skip_lint": {
                    "type": "boolean",
                    "description": "Suppress the embedded UI lint of the affected object (default false). Only for bulk programmatic edits.",
                },
                "full_lint": {
                    "type": "boolean",
                    "description": "Return the whole-form lint instead of only the edited controls' violations (default false).",
                },
            },
            "required": ["db_path", "object_type", "object_name", "controls"],
        },
    ),
    types.Tool(
        name="access_lint_form",
        description=(
            "NOT a designer and NOT aesthetics — expect zero 'good design' from this. "
            "It is a deterministic checker of the OBVIOUS, mechanically-verifiable "
            "stuff only (a seatbelt, not a stylist). Returns structured "
            "JSON violations the agent should fix BEFORE declaring a layout done: "
            "contrast (WCAG white-on-white etc.), overlap, out-of-bounds, text "
            "truncation, sibling inconsistency, misalignment, zero-size/invisible. "
            "summary.verdict is PASS / REVIEW / FAIL. Static (one export, no Design "
            "view). measure='auto' tries Access WizHook for exact text width and "
            "falls back to a heuristic. The same engine runs automatically on every "
            "control mutation (see the 'lint' block in those tools' results)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"], "default": "form"},
                "object_name": {"type": "string", "description": "Form/report name"},
                "rules": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Subset of rule ids to run; omit for all. Ids: contrast, overlap, out_of_bounds, truncation, sibling_inconsistency, misalignment, invisible_or_zero_size, grid_alignment, spacing_consistency, edge_margin, hierarchy, generic_font (the last 5 are info-only design-quality checks).",
                },
                "measure": {
                    "type": "string",
                    "enum": ["auto", "wizhook", "heuristic"],
                    "description": "Text-width source for truncation. 'wizhook' = exact (needs compiled VBA); 'heuristic' = no COM; 'auto' tries wizhook then falls back. Default 'auto'.",
                },
                "include_screenshot": {
                    "type": "boolean",
                    "description": "Also capture a PNG of the form and return its path (default false).",
                },
                "max_violations": {
                    "type": "integer",
                    "description": "Cap on returned violations (default 200; info dropped first, errors kept).",
                },
            },
            "required": ["db_path", "object_name"],
        },
    ),
    # -- Tips / knowledge base -----------------------------------------------
    types.Tool(
        name="access_tips",
        description="Tips and gotchas for working with Access via MCP. Topics: eval, controls, gotchas, sql, vbe, compile, design_vbe, macros, lint, layout, design, subform_tabcontrol, reports. Without topic returns the list.",
        inputSchema={
            "type": "object",
            "properties": {
                "topic": {"type": "string", "description": "Topic name, or empty for the list of topics"},
            },
        },
    ),
    # -- Screenshot + UI Automation ------------------------------------------
    types.Tool(
        name="access_screenshot",
        description="Captures the Access window as PNG. Optionally opens a form/report before capturing. Returns path, dimensions and metadata. wait_ms pumps Windows messages (Timer events, ActiveX init).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {
                    "type": "string",
                    "enum": ["form", "report"],
                    "description": "Object type to open before capturing (optional)",
                },
                "object_name": {
                    "type": "string",
                    "description": "Form/report name to open (requires object_type)",
                },
                "output_path": {
                    "type": "string",
                    "description": "Output PNG path (auto if omitted)",
                },
                "wait_ms": {
                    "type": "integer",
                    "default": 300,
                    "description": "Wait in ms after opening object (0 = instant)",
                },
                "max_width": {
                    "type": "integer",
                    "default": 1920,
                    "description": "Max image width in px",
                },
                "open_timeout_sec": {
                    "type": "integer",
                    "default": 30,
                    "description": "Max seconds waiting for OpenForm/OpenReport. If Form_Load takes longer (slow OpenRecordset), ESC is sent and error is raised. Default 30.",
                },
                "view": {
                    "type": "string",
                    "enum": ["normal", "design", "preview", "datasheet"],
                    "default": "normal",
                    "description": "View mode: 'normal' (default, fires events), 'design' (no events fire, safe for Modal/PopUp forms), 'preview' (print preview), 'datasheet'.",
                },
            },
            "required": ["db_path"],
        },
    ),
    types.Tool(
        name="access_ui_click",
        description="Click at image coordinates on the Access window. Coordinates are relative to a previous screenshot (image_width required for scaling).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "x": {"type": "integer", "description": "X coordinate in image space"},
                "y": {"type": "integer", "description": "Y coordinate in image space"},
                "image_width": {
                    "type": "integer",
                    "description": "Screenshot width used for the coordinates",
                },
                "click_type": {
                    "type": "string",
                    "enum": ["left", "double", "right"],
                    "default": "left",
                    "description": "Click type: left, double, right",
                },
                "wait_after_ms": {
                    "type": "integer",
                    "default": 200,
                    "description": "Wait in ms after click",
                },
            },
            "required": ["db_path", "x", "y", "image_width"],
        },
    ),
    # -- Search data (across tables) -----------------------------------------
    types.Tool(
        name="access_search_data",
        description=(
            "Searches a text string in any Text/Memo field of any LOCAL table. "
            "Skips system tables (MSys*, ~*) and linked tables. "
            "Returns matches grouped by table with an excerpt around each hit. "
            "Use `tables` to restrict the scan to a list of table names. "
            "Jet LIKE is case-insensitive by default; pass match_case=true to "
            "filter the result set further. Results are capped per-table and total."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "search_text": {"type": "string", "description": "Text to find (substring match, case-insensitive by default)"},
                "tables": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional. Restrict to these tables. Default: all local non-system tables.",
                },
                "max_results_per_table": {"type": "integer", "default": 50,
                                          "description": "Cap matches per table (default: 50)"},
                "max_results_total": {"type": "integer", "default": 500,
                                      "description": "Cap matches across the whole search (default: 500)"},
                "match_case": {"type": "boolean", "default": False,
                               "description": "If true, filters out rows where Jet matched only by case-folding"},
            },
            "required": ["db_path", "search_text"],
        },
    ),
    # -- Clone object --------------------------------------------------------
    types.Tool(
        name="access_clone_object",
        description=(
            "Clones a form, report, module, class_module, query or macro to a new name. "
            "Internally uses SaveAsText → LoadFromText, preserving binary sections "
            "(PrtMip, PrtDevMode, NameMap, GUID...) and VBA code-behind. "
            "Refuses to overwrite an existing target unless overwrite=true."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string",
                                "enum": ["form", "report", "module", "class_module", "query", "macro"]},
                "source_name": {"type": "string", "description": "Existing object name"},
                "target_name": {"type": "string", "description": "New object name"},
                "overwrite": {"type": "boolean", "default": False,
                              "description": "Delete target first if it already exists"},
            },
            "required": ["db_path", "object_type", "source_name", "target_name"],
        },
    ),
    # -- Tab order management ------------------------------------------------
    types.Tool(
        name="access_manage_tab_order",
        description=(
            "Reads or sets the TabIndex of controls on a form/report. "
            "Actions: 'get' (returns controls grouped by section, ordered by TabIndex), "
            "'set' (assigns TabIndex 0..N-1 in the order of `tab_order`), "
            "'auto_renumber' (re-sequences current TabIndex values to be contiguous "
            "0..N-1 — useful after deleting controls). Skips controls that don't "
            "support TabIndex (Label, Line, Rectangle, Image, PageBreak)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "action": {"type": "string", "enum": ["get", "set", "auto_renumber"]},
                "tab_order": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "[set] Ordered list of control names — TabIndex assigned 0..N-1 in this order",
                },
                "section": {
                    "type": "string",
                    "description": "Optional. Restrict the operation to a single section name (e.g. 'Detail', 'FormHeader')",
                },
            },
            "required": ["db_path", "object_type", "object_name", "action"],
        },
    ),
    # -- Conditional formatting ----------------------------------------------
    types.Tool(
        name="access_manage_format_conditions",
        description=(
            "Lists, adds, modifies or deletes the conditional formatting rules of a text box or "
            "combo box on a form/report. No VBA execution needed. Actions: 'list', 'add' "
            "(at the end), 'modify' and 'delete' (one rule, by index) and 'delete_all'. 'modify' "
            "keeps the position and whatever you don't pass: props one by one, and the test "
            "(type, operator and expressions) as a whole. When several rules "
            "are true, Access applies only the first one; rules after a data bar are never "
            "applied, so add the data bar last. Changed and deleted rules are returned as they were. Example, overdue orders in red: action='add', "
            "type='expression', expression1='[ShippedDate] Is Null And "
            "[RequiredDate]<Date()', props={ForeColor: 255, FontBold: true}."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "object_type": {"type": "string", "enum": ["form", "report"]},
                "object_name": {"type": "string", "description": "Form/report name"},
                "control_name": {"type": "string", "description": "Text box or combo box name"},
                "action": {"type": "string", "enum": ["list", "add", "modify", "delete", "delete_all"]},
                "type": {"type": "string", "enum": ["field_value", "expression", "has_focus", "data_bar"],
                         "description": "[add, modify] What the rule tests: the control's value, any expression, or whether the control has the focus. data_bar draws a bar as long as the value instead"},
                "operator": {"type": "string",
                             "enum": ["between", "not_between", "equal", "not_equal", "greater_than",
                                      "less_than", "greater_than_or_equal", "less_than_or_equal"],
                             "description": "[add, modify] Required for field_value only"},
                "expression1": {"type": "string",
                                "description": "[add, modify] Value to compare with, or the expression. As text: 0, \"Open\", #1/31/2026#, [OtherField]"},
                "expression2": {"type": "string", "description": "[add, modify] Second value, for between / not_between only"},
                "props": {"type": "object",
                          "description": (
                              "[add, modify] BackColor, ForeColor (BGR Long: red=255), FontBold, FontItalic, "
                              "FontUnderline, Enabled (forms only). For data_bar: BackColor (the bar; black if omitted), "
                              "ShowBarOnly (hides the number), ShortestBarLimit / LongestBarLimit "
                              "('automatic', 'number' or 'percent') and, unless automatic, "
                              "ShortestBarValue / LongestBarValue")},
                "index": {"type": "integer", "description": "[modify, delete] Which rule, counted from 0 as in 'list'"},
            },
            "required": ["db_path", "object_type", "object_name", "control_name", "action"],
        },
    ),
    types.Tool(
        name="access_ui_type",
        description="Types text or sends keyboard shortcuts to the Access window. Use 'text' for normal text, 'key' for special keys (enter, tab, escape, f1-f12, etc.), 'modifiers' for combinations (ctrl, shift, alt).",
        inputSchema={
            "type": "object",
            "properties": {
                "db_path": {"type": "string", "description": "Path to .accdb/.mdb file"},
                "text": {
                    "type": "string",
                    "description": "Text to type (normal characters)",
                },
                "key": {
                    "type": "string",
                    "description": "Special key: enter, tab, escape, backspace, delete, up, down, left, right, home, end, f1-f12, space, pageup, pagedown",
                },
                "modifiers": {
                    "type": "string",
                    "description": "Modifiers: ctrl, shift, alt, ctrl+shift — combined with key",
                },
                "wait_after_ms": {
                    "type": "integer",
                    "default": 100,
                    "description": "Wait in ms after typing",
                },
            },
            "required": ["db_path"],
        },
    ),
]

# ---------------------------------------------------------------------------
# Schema fixup: accept "integer" and "boolean" as strings too
# ---------------------------------------------------------------------------

def _fixup_schema(schema: dict, is_root: bool = False) -> None:
    """Recursively widen scalar/structured types in a JSON Schema to also
    accept strings.  Some MCP clients serialize every argument as a string
    (numbers, booleans, even arrays/objects as JSON-encoded strings), so the
    schema must tolerate string input that coerce_arguments() then parses.

    The root inputSchema MUST keep ``type == "object"`` as a string — MCP
    clients (Claude Code in particular) validate that exact literal and
    reject ``["object", "string"]`` with 'invalid_value' on every tool.
    Pass is_root=True for the inputSchema container; widening still applies
    to nested property schemas."""
    if not isinstance(schema, dict):
        return
    t = schema.get("type")
    if not is_root:
        if t == "integer":
            schema["type"] = ["integer", "string"]
        elif t == "boolean":
            schema["type"] = ["boolean", "string"]
        elif t == "number":
            schema["type"] = ["number", "string"]
        elif t == "array":
            schema["type"] = ["array", "string"]
        elif t == "object":
            schema["type"] = ["object", "string"]
    for key in ("properties", "patternProperties"):
        block = schema.get(key)
        if isinstance(block, dict):
            for v in block.values():
                _fixup_schema(v)
    for key in ("items", "additionalProperties"):
        sub = schema.get(key)
        if isinstance(sub, dict):
            _fixup_schema(sub)

for _tool in TOOLS:
    _fixup_schema(_tool.inputSchema, is_root=True)

# Build schema index for argument coercion at call time
_TOOL_SCHEMA_INDEX: dict[str, dict] = {t.name: t.inputSchema for t in TOOLS}


def coerce_arguments(name: str, arguments: dict) -> dict:
    """Convert string arguments to the expected type based on the tool schema.

    Handles clients that serialize every argument as a string — including
    arrays and objects, which arrive as JSON-encoded strings."""
    schema = _TOOL_SCHEMA_INDEX.get(name)
    if not schema:
        return arguments
    props = schema.get("properties", {})
    for key, val in list(arguments.items()):
        if not isinstance(val, str):
            continue
        pdef = props.get(key, {})
        ptypes = pdef.get("type")
        if not isinstance(ptypes, list):
            continue
        if "integer" in ptypes:
            try:
                arguments[key] = int(val)
            except (ValueError, TypeError):
                pass
        elif "number" in ptypes:
            try:
                arguments[key] = float(val)
            except (ValueError, TypeError):
                pass
        elif "boolean" in ptypes:
            arguments[key] = val.strip().lower() in ("true", "1", "yes", "y", "on", "si", "sí")
        elif "array" in ptypes or "object" in ptypes:
            stripped = val.strip()
            if not stripped:
                continue
            # Only attempt JSON parse if it looks like JSON — avoids turning
            # accidental string "[INFO]" or "{name}" into a parse error.
            first = stripped[0]
            expect_array = "array" in ptypes
            expect_object = "object" in ptypes
            if (expect_array and first == "[") or (expect_object and first == "{"):
                try:
                    import json
                    arguments[key] = json.loads(stripped)
                except (ValueError, TypeError):
                    pass
    return arguments
