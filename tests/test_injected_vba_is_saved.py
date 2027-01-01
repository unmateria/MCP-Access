"""
Pure-Python unit tests: VBA injected into a form or report must be saved.

No COM / no Access needed.

access_set_code and access_import_text put the code of a form or report in its
module through VBE, but did not save it.  Access dropped it without any error
when the database was closed: on switching to another one, and in
access_compact_repair, access_compile_vba and access_decompile_compact.

Run with:
    python -m pytest tests/test_injected_vba_is_saved.py
    python tests/test_injected_vba_is_saved.py
"""

import os
import sys
from types import SimpleNamespace

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import code, controls, vbe  # noqa: E402
from mcp_access.core import AC_TYPE  # noqa: E402


@pytest.mark.parametrize("object_type", ["form", "report"])
@pytest.mark.parametrize("module", [code, controls], ids=["set_code", "import_text"])
def test_injected_code_is_saved_after_writing_it(module, object_type, monkeypatch):
    events = []
    cm = SimpleNamespace(
        CountOfLines=0,
        InsertLines=lambda line, text: events.append("insert"),
    )
    monkeypatch.setattr(module, "_open_in_design", lambda *a: None)
    monkeypatch.setattr(module, "_get_design_obj", lambda *a: SimpleNamespace())
    monkeypatch.setattr(module, "_save_and_close", lambda *a: events.append("close design"))
    monkeypatch.setattr(vbe, "_get_code_module", lambda *a: cm)
    monkeypatch.setattr(vbe, "_save_vbe_module",
                        lambda app, ac_type, name: events.append(("save", ac_type, name)))

    module._inject_vba_after_import(None, object_type, "objA", "Public Sub A()\nEnd Sub")

    assert events == ["close design", "insert", ("save", AC_TYPE[object_type], "objA")]


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
