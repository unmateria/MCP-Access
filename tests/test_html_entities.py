"""
Pure-Python unit tests: the VBE write tools must store code exactly as sent.

No COM / no Access needed.

access_vbe_patch_proc, access_vbe_replace_lines and access_vbe_append ran
html.unescape() on the code they received, so VBA that builds HTML was
changed on its way into the module: "&lt;" became "<".

Run with:
    python -m pytest tests/test_html_entities.py
    python tests/test_html_entities.py
"""

import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import vbe  # noqa: E402

LINES = [
    '    s = Replace(s, "&", "&amp;")',
    '    s = Replace(s, "<", "&lt;")',
    '    s = s & "&nbsp;"',
]


class _FakeCodeModule:
    """Stand-in for a VBE CodeModule that can be written to."""

    CountOfDeclarationLines = 0

    def __init__(self, text):
        self._lines = text.split("\r\n")

    @property
    def CountOfLines(self):
        return len(self._lines)

    def Lines(self, start, count):
        return "\r\n".join(self._lines[start - 1:start - 1 + count])

    def DeleteLines(self, start, count):
        del self._lines[start - 1:start - 1 + count]

    def InsertLines(self, start, text):
        self._lines[start - 1:start - 1] = text.split("\r\n")


@pytest.fixture
def module(monkeypatch):
    """A fake module behind the real tool functions, so no Access is needed."""
    cm = _FakeCodeModule("Public Sub First()\r\n    'old\r\nEnd Sub")
    monkeypatch.setattr(vbe._Session, "connect", lambda *a, **k: None)
    monkeypatch.setattr(vbe, "_close_form_design_view", lambda *a: None)
    monkeypatch.setattr(vbe, "_get_code_module", lambda *a: cm)
    monkeypatch.setattr(vbe, "_save_vbe_module", lambda *a: None)
    return cm


@pytest.mark.parametrize("line", LINES)
def test_append_stores_entities_as_sent(module, line):
    vbe.ac_vbe_append("x.accdb", "module", "m", f"Public Sub Second()\n{line}\nEnd Sub")
    assert module._lines[-2] == line


@pytest.mark.parametrize("line", LINES)
def test_replace_lines_stores_entities_as_sent(module, line):
    vbe.ac_vbe_replace_lines("x.accdb", "module", "m", start_line=2, count=1, new_code=line)
    assert module._lines[1] == line


@pytest.mark.parametrize("line", LINES)
def test_replace_lines_batch_stores_entities_as_sent(module, line):
    vbe.ac_vbe_replace_lines("x.accdb", "module", "m",
                             operations=[{"start_line": 2, "count": 1, "new_code": line}])
    assert module._lines[1] == line


@pytest.mark.parametrize("line", LINES)
def test_patch_stores_entities_as_sent(line):
    r = vbe._apply_patches("    'old", [{"find": "    'old", "replace": line}], proc_name="First")
    assert r["code"] == line


def test_patch_anchor_with_entity_does_not_match_the_plain_character():
    """It used to look for "<" instead, and changed the first argument."""
    r = vbe._apply_patches('    s = Replace(s, "<", "&lt;")',
                           [{"find": '"&lt;"', "replace": '"&gt;"'}], proc_name="First")
    assert r["code"] == '    s = Replace(s, "<", "&gt;")'


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
