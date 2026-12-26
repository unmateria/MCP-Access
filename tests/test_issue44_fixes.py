"""
Pure-Python unit test for issue #44: access_set_code double-spaced class modules.

No COM / no Access needed.

Root cause
----------
_ensure_class_module_header() normalised the class-module text to CRLF, and
write_tmp() then wrote the temp file in text mode, so Python's newline
translation turned each "\\r\\n" into "\\r\\r\\n" -- a blank line after every
source line once LoadFromText read it back.  Standard modules skip the helper
and were therefore unaffected.

Fix
---
_ensure_class_module_header() now emits LF-only endings, matching the
standard-module path.  write_tmp()'s single text-mode translation then produces
exactly one "\\r\\n" per line on disk.

Run with:
    python -m pytest tests/test_issue44_fixes.py
    python tests/test_issue44_fixes.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access.code import _ensure_class_module_header  # noqa: E402
from mcp_access.helpers import write_tmp  # noqa: E402


# A class module as a caller would send it: LF line endings, with one
# intentional blank line between the Option header and the first declaration.
_SAMPLE = (
    "Option Compare Database\n"
    "Option Explicit\n"
    "\n"
    "Private m_x As Long\n"
)


def _simulate_windows_text_write(text):
    """Mirror what write_tmp() does on write.

    write_tmp() uses open(path, "w", ...) -- text mode with default newline
    handling -- so on Windows every "\\n" becomes "\\r\\n" while an existing
    "\\r" is left untouched.  That is exactly str.replace("\\n", "\\r\\n").
    """
    return text.replace("\n", "\r\n")


def test_header_is_lf_only():
    """The helper must hand write_tmp LF-only text; otherwise the text-mode
    write doubles every line ending."""
    out = _ensure_class_module_header(_SAMPLE, "clsFoo")
    assert "\r" not in out


def test_no_double_spacing_after_text_mode_write():
    """End-to-end: after the text-mode write there is no doubled "\\r\\r\\n",
    the 4 class attribute lines are present, and the body lines survive with
    no blank line injected between them (the one intentional blank stays
    single)."""
    out = _ensure_class_module_header(_SAMPLE, "clsFoo")
    on_disk = _simulate_windows_text_write(out)

    assert "\r\r\n" not in on_disk
    assert "Attribute VB_GlobalNameSpace = False\r\n" in on_disk
    assert "Attribute VB_Exposed = False\r\n" in on_disk
    assert "Private m_x As Long\r\n" in on_disk
    # the single intentional blank line is preserved, not multiplied
    assert "Option Explicit\r\n\r\nPrivate m_x As Long" in on_disk


def test_idempotent_when_attributes_present():
    """Re-processing text that already carries the attribute block (a
    round-trip from access_get_code) stays LF-only and adds no second header."""
    out1 = _ensure_class_module_header(_SAMPLE, "clsFoo")
    out2 = _ensure_class_module_header(out1, "clsFoo")
    assert "\r" not in out2
    assert out2.count("Attribute VB_GlobalNameSpace") == 1


def test_write_tmp_writes_the_same_bytes_for_any_line_ending(tmp_path):
    """Standard modules skip the class header helper, so write_tmp itself has
    to cope with a caller that sends CRLF."""
    expected = _SAMPLE.replace("\n", os.linesep)
    for encoding in ("cp1252", "utf-16"):
        for newline in ("\n", "\r\n", "\r"):
            path = tmp_path / "module.txt"
            write_tmp(str(path), _SAMPLE.replace("\n", newline), encoding=encoding)
            assert path.read_bytes().decode(encoding) == expected


if __name__ == "__main__":
    test_header_is_lf_only()
    test_no_double_spacing_after_text_mode_write()
    test_idempotent_when_attributes_present()
    print("OK")
