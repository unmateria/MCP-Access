"""
Shared helpers: temp file I/O, binary section handling, value coercion, text matching.
"""

import functools
import os
import re
import tempfile
from datetime import datetime
from typing import Any

from .core import AC_TYPE, _Session, _parsed_controls_cache, log
from .constants import BINARY_SECTIONS


# ---------------------------------------------------------------------------
# Temp file I/O
# ---------------------------------------------------------------------------

def read_tmp(path: str) -> tuple[str, str]:
    """
    Reads a file exported by Access.
    Returns (content, encoding_used).
    Detects UTF-16 with BOM before trying utf-8/cp1252.

    UTF-8 is tried before cp1252 because cp1252 is single-byte and
    almost never raises UnicodeDecodeError, which means files that
    are actually UTF-8 would be silently mis-decoded as cp1252 with
    garbled multi-byte sequences (mojibake).
    """
    with open(path, "rb") as f:
        bom = f.read(2)
    if bom in (b"\xff\xfe", b"\xfe\xff"):
        with open(path, encoding="utf-16") as f:
            return f.read(), "utf-16"
    for enc in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            with open(path, encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    with open(path, encoding="utf-8", errors="replace") as f:
        return f.read(), "utf-8"


def write_tmp(path: str, content: str, encoding: str = "utf-16") -> None:
    """
    Writes content for Access to read with LoadFromText.
    Default utf-16 (Access .accdb expects UTF-16LE with BOM).

    Uses errors="strict" so that non-encodable characters (e.g. emoji or
    Asian characters in a cp1252-targeted .bas module) surface as a clear
    UnicodeEncodeError instead of being silently replaced with `?` —
    silent corruption used to be possible because we wrote with
    errors="replace".

    Line endings are collapsed to LF first: the text-mode write turns each
    LF into CRLF, so a CRLF coming from the caller would reach the disk as
    CR CR LF and Access would show a blank line after every line (#44).
    """
    content = content.replace("\r\n", "\n").replace("\r", "\n")
    try:
        with open(path, "w", encoding=encoding, errors="strict") as f:
            f.write(content)
    except UnicodeEncodeError as e:
        # Surface a single, actionable message: what failed, where, and
        # the offending substring.  The dispatcher wraps this into the
        # tool error and the caller can decide to recode in UTF-16.
        snippet = content[max(0, e.start - 20):e.start] + \
                  "[" + content[e.start:e.end] + "]" + \
                  content[e.end:min(len(content), e.end + 20)]
        raise UnicodeEncodeError(
            e.encoding, e.object, e.start, e.end,
            f"cannot encode character(s) at offset {e.start}-{e.end} "
            f"with {encoding!r}: ...{snippet!r}... "
            f"(VBA modules must be in the system ANSI codepage; "
            f"use only ASCII or codepage-compatible characters)"
        ) from None


# ---------------------------------------------------------------------------
# Binary section handling (forms/reports)
# ---------------------------------------------------------------------------

def strip_binary_sections(text: str) -> str:
    """
    Strips binary sections from an Access form/report export.
    Reduces size ~20x without affecting VBA or controls.
    """
    lines = text.splitlines(keepends=True)
    result: list[str] = []
    skip_depth = 0
    skip_indent = ""

    for line in lines:
        rstripped = line.rstrip("\r\n")
        stripped = rstripped.lstrip()
        indent = rstripped[: len(rstripped) - len(stripped)]

        if skip_depth > 0:
            if stripped == "End" and indent == skip_indent:
                skip_depth -= 1
            continue

        if re.match(r"^Checksum\s*=\s*", rstripped):
            continue

        m = re.match(r"^(\s*)(\w+)\s*=\s*Begin\s*$", rstripped)
        if m and m.group(2) in BINARY_SECTIONS:
            skip_indent = m.group(1)
            skip_depth = 1
            continue

        result.append(line)

    return "".join(result)


_TOP_BEGIN_RE = re.compile(r"^Begin\s+(?:Form|Report)\s*$", re.IGNORECASE)
_BINARY_PROP_RE = re.compile(r"^(\s*)(\w+)\s*=\s*Begin\s*$")
_NAME_RE = re.compile(r'^Name\s*=\s*"(.*)"\s*$')
_PROP_RE = re.compile(r"^(\w+)\s*=")


def _owner_frames(lines: list[str]) -> list[dict]:
    """
    Walks a form/report export and returns one record per owner block: the
    top-level Form/Report (key ""), each section and each control (key = its
    `Name`, None for the nameless prototypes of the defaults block).  The key
    is resolved when the owner closes: Access does not guarantee `Name =`
    comes first.

    Per owner:
    - `binary`: {block name: (anchor, text)} for its own `X = Begin ... End`
      binary blocks, `anchor` being the property right before the block
      ("" = first thing in the owner);
    - `props`: {property name: index of its last physical line}, wrapped
      continuation lines included, plus "" for the owner's `Begin` line;
    - `insert`: its first bare child `Begin`, else its own closing `End`.
      LoadFromText rejects a property after the child block
      ("Expected: 'End'. Found: RecSrcDt").
    """
    frames: list[dict] = []
    # dict = owner, None = bare `Begin`, str = non-binary `X = Begin` block
    stack: list[dict | str | None] = []
    top_seen = False
    i = 0
    while i < len(lines):
        rstripped = lines[i].rstrip("\r\n")
        s = rstripped.strip()
        owner = stack[-1] if stack and isinstance(stack[-1], dict) else None

        if s == "End":
            frame = stack.pop() if stack else None
            if isinstance(frame, dict):
                if frame["insert"] is None:
                    frame["insert"] = i
                frames.append(frame)
            elif isinstance(frame, str) and stack and isinstance(stack[-1], dict):
                stack[-1]["props"][frame] = i
        elif s == "Begin":
            if owner is not None and owner["insert"] is None:
                owner["insert"] = i
            stack.append(None)
        elif s.startswith("Begin "):
            is_top = not top_seen and bool(_TOP_BEGIN_RE.match(s))
            top_seen = top_seen or is_top
            indent = rstripped[: len(rstripped) - len(rstripped.lstrip())]
            stack.append({"key": "" if is_top else None, "insert": None,
                          "indent": indent + "    ", "binary": {},
                          "props": {"": i}, "last": ""})
        else:
            m = _BINARY_PROP_RE.match(rstripped)
            if m and m.group(2) in BINARY_SECTIONS and owner is not None:
                j = i + 1
                while j < len(lines):
                    bl = lines[j].rstrip("\r\n")
                    if bl.strip() == "End" and bl[: len(bl) - len(bl.lstrip())] == m.group(1):
                        break
                    j += 1
                owner["binary"][m.group(2)] = (owner["last"], "".join(lines[i:j + 1]))
                i = j + 1
                continue
            if m:
                if owner is not None:
                    owner["last"] = m.group(2)
                stack.append(m.group(2))
            elif owner is not None:
                p = _PROP_RE.match(s)
                if p:
                    owner["last"] = p.group(1)
                    if owner["key"] is None and p.group(1) == "Name":
                        n = _NAME_RE.match(s)
                        if n:
                            owner["key"] = n.group(1)
                if p or s.startswith('"'):
                    owner["props"][owner["last"]] = i
        i += 1
    return frames


def extract_binary_blocks(text: str) -> dict[str, dict[str, tuple[str, str]]]:
    """
    Extracts the binary Begin...End blocks of an export, grouped by owner:
    {"": {form-level blocks}, "<section or control name>": {"GUID": ...}},
    each block as (anchor property, text).

    Sections and controls carry their own `GUID = Begin` blocks.  Keying by
    block name alone let the last one (the FormFooter's) overwrite the form's
    GUID and dropped the rest, which Access does not regenerate.
    """
    lines = text.splitlines(keepends=True)
    return {f["key"]: f["binary"] for f in _owner_frames(lines)
            if f["key"] is not None and f["binary"]}


def _reindent(block: str, indent: str) -> str:
    lines = block.splitlines(keepends=True)
    base = lines[0][: len(lines[0]) - len(lines[0].lstrip())]
    text = "".join(indent + l[len(base):] if l.startswith(base) else l for l in lines)
    return text if text.endswith("\n") else text + "\n"


def inject_binary_blocks(code: str, blocks: dict[str, dict[str, tuple[str, str]]]) -> str:
    """
    Puts each owner's binary blocks back inside the same owner (matched by
    name) in `code`, right after the property that preceded them in the
    original export, so an unedited round trip reproduces Access's own layout
    byte for byte.  If the anchor property is gone, the block goes before the
    owner's child block.  Blocks whose owner no longer exists (control
    renamed or deleted) are dropped.
    """
    lines = code.splitlines(keepends=True)
    inserts: dict[int, list[str]] = {}
    restored = 0
    for frame in _owner_frames(lines):
        found = blocks.get(frame["key"]) if frame["key"] is not None else None
        if not found:
            continue
        restored += 1
        for anchor, text in found.values():
            pos = frame["props"][anchor] + 1 if anchor in frame["props"] else frame["insert"]
            inserts.setdefault(pos, []).append(_reindent(text, frame["indent"]))
    log.info("inject_binary_blocks: restored blocks for %d of %d owners",
             restored, len(blocks))

    result: list[str] = []
    for i, line in enumerate(lines):
        result.extend(inserts.get(i, ()))
        result.append(line)
    return "".join(result)


def restore_binary_sections(app: Any, object_type: str, name: str, new_code: str) -> str:
    """
    Re-injects binary sections from the current export of the object.
    """
    fd, tmp = tempfile.mkstemp(suffix=".txt", prefix="access_mcp_orig_")
    os.close(fd)
    try:
        try:
            app.SaveAsText(AC_TYPE[object_type], name, tmp)
        except Exception:
            log.info("restore_binary_sections: '%s' does not exist yet", name)
            return new_code
        original, _enc = read_tmp(tmp)
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass

    blocks = extract_binary_blocks(original)
    if not blocks:
        return new_code
    return inject_binary_blocks(new_code, blocks)


# ---------------------------------------------------------------------------
# Value coercion and text matching
# ---------------------------------------------------------------------------

def coerce_prop(value: Any) -> Any:
    """Converts strings to int/bool as appropriate for COM properties."""
    if isinstance(value, (int, float, bool)):
        return value
    if isinstance(value, str):
        low = value.lower()
        if low in ("true", "yes", "-1"):
            return True
        if low in ("false", "no", "0"):
            return False
        try:
            return int(value)
        except ValueError:
            pass
        try:
            return float(value)
        except ValueError:
            pass
    return value


# LIBID of the Access object library.  Its version has been 9.0 since Access 2000.
_ACCESS_LIBID = "{4AFFC9A0-5F99-101B-AF4E-00AA003F0F07}"


@functools.lru_cache(maxsize=1)
def _text_property_names() -> frozenset:
    """Lower-case names of the properties Access declares as String.

    Read once from the registered Access type library.  A name that is a String
    on one object and another type elsewhere (only Value and Description) is
    left out.  Without a type library the set is empty: everything is coerced.
    """
    try:
        import pythoncom
        lib = pythoncom.LoadRegTypeLib(_ACCESS_LIBID, 9, 0, 0)
        types: dict = {}
        for i in range(lib.GetTypeInfoCount()):
            info = lib.GetTypeInfo(i)
            attr = info.GetTypeAttr()
            for f in range(attr.cFuncs):
                func = info.GetFuncDesc(f)
                if func.invkind == pythoncom.INVOKE_PROPERTYPUT and func.args:
                    name = info.GetNames(func.memid)[0].lower()
                    types.setdefault(name, set()).add(func.args[-1][0])
        return frozenset(n for n, t in types.items() if t == {pythoncom.VT_BSTR})
    except Exception as exc:
        log.warning("Access type library not readable, text properties "
                    "will be coerced: %s", exc)
        return frozenset()


def coerce_named_prop(name: str, value: Any) -> Any:
    """coerce_prop, except that text for a String property stays as it is.

    Otherwise Caption "No" is stored as "False", and Tag "007" as "7".
    """
    if isinstance(value, str) and name.lower() in _text_property_names():
        return value
    return coerce_prop(value)


def text_matches(needle: str, haystack: str, match_case: bool, use_regex: bool) -> bool:
    """Matches needle against haystack: plain substring or regex."""
    if use_regex:
        flags = 0 if match_case else re.IGNORECASE
        return re.search(needle, haystack, flags) is not None
    if not match_case:
        return needle.lower() in haystack.lower()
    return needle in haystack


def serialize_value(val: Any) -> Any:
    """Converts non-serializable COM types to JSON-safe values."""
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.isoformat()
    try:
        from decimal import Decimal
        if isinstance(val, Decimal):
            return float(val)
    except ImportError:
        pass
    if isinstance(val, (bytes, memoryview)):
        return f"<binary {len(val)} bytes>"
    return val


# ---------------------------------------------------------------------------
# Form/report code-behind splitter (shared by code.py + controls.py)
# ---------------------------------------------------------------------------

def split_code_behind(code: str) -> tuple[str, str]:
    """
    Splits a form/report text into (form_text, vba_code).
    If the code contains 'CodeBehindForm' or 'CodeBehindReport', it splits it.
    Returns (form_text_without_vba, vba_code) where vba_code may be empty.
    The form_text is cleaned of HasModule if there is VBA (it will be injected later).

    Matches only on its own line — Access export emits the marker as a
    bare header, so this guards against false positives where the literal
    string happens to appear inside a property value (e.g. a Caption).
    """
    for marker in ("CodeBehindForm", "CodeBehindReport"):
        m = re.search(r"(?m)^\s*" + re.escape(marker) + r"\s*$", code)
        if m:
            idx = m.start()
            form_part = code[:idx].rstrip() + "\n"
            vba_part = code[idx:].split("\n", 1)
            vba_code = vba_part[1] if len(vba_part) > 1 else ""
            vba_lines = []
            for line in vba_code.splitlines():
                stripped = line.strip()
                if stripped.startswith("Attribute VB_"):
                    continue
                vba_lines.append(line)
            vba_code = "\n".join(vba_lines).strip()
            return form_part, vba_code
    return code, ""


# ---------------------------------------------------------------------------
# SaveAsText property values: wrapped continuations and octal escapes
# ---------------------------------------------------------------------------

# A continuation line of a long property value is, after .strip(), ONLY a
# quoted literal. Inside a control block at depth 1 nothing else has that
# shape (every other line is `Name =value`, `Begin ...` or `End`).
_WRAPPED_VALUE_RE = re.compile(r'^"(.*)"\s*$')

_ACCESS_ESCAPE_RE = re.compile(r"\\(\d{3})")


def join_wrapped_value(lines: list[str], idx: int, value: str) -> tuple[str, int]:
    r"""Join the continuation lines SaveAsText writes after a long property value.

    Access splits any long quoted value across several physical lines::

        ControlSource ="=FormatPercent(((Nz([a])+Nz([b])-Nz([c]))*1"
            "00)/Nz([Total])/100)"

    Reading only the first line yields a syntactically plausible expression that
    means something else entirely, with nothing in the output to say so.

    ``idx`` indexes the ``Name =value`` line and ``value`` is the raw right-hand
    side; returns (full value, last index consumed). Fragments are concatenated
    WITHOUT a separator.

    Quotes are removed **by position**, never with ``.strip('"')``: Access
    writes an embedded quote escaped as ``\\"``, so a value ending in one
    (``ControlSource ="=\\"Total\\""``) loses its closing quote to a strip,
    which chews through both trailing quote characters. Measured on a real
    Access 2016 export — that is v0.7.62's fix, and the only case whose output
    changed. A value with no quotes of its own is unaffected: ``"Total"`` still
    yields ``Total``.
    """
    v = value.strip()
    if not v.startswith('"'):
        return v.strip('"'), idx

    frags: list[str] = []
    j = idx + 1
    while j < len(lines):
        m = _WRAPPED_VALUE_RE.match(lines[j].rstrip("\r\n").strip())
        if not m:
            break
        frags.append(m.group(1))
        j += 1

    head = _unquote(v)
    if not frags:
        return head, idx
    return head + "".join(frags), j - 1


def _unquote(v: str) -> str:
    """Strip the delimiting quotes of an export value by position.

    Falls back to ``.strip('"')`` for a value that is not a well-formed quoted
    literal (a truncated or hand-edited export), which is what the parser did
    before v0.7.62.
    """
    if len(v) >= 2 and v.startswith('"') and v.endswith('"'):
        return v[1:-1]
    return v.strip('"')


def decode_access_escapes(s: str) -> str:
    r"""Decode the octal escapes SaveAsText writes for embedded characters.

    A caption holding a line break exports as ``\015\012`` and an embedded
    quote as ``\042``. This is for display only — the raw value stays the
    source of truth, because that is what LoadFromText expects back.
    """
    def _sub(m) -> str:
        try:
            return chr(int(m.group(1), 8))
        except ValueError:      # 8 and 9 are not octal digits — leave as-is
            return m.group(0)
    return _ACCESS_ESCAPE_RE.sub(_sub, s)
