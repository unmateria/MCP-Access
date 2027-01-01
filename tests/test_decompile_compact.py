"""
Pure-Python unit tests: access_decompile_compact reports whether the VBA compiled.

No COM / no Access needed.

RunCommand(acCmdCompileAndSaveAllModules) doesn't raise when the code has a
compile error, so the tool returned the same result for a database that
compiles and one that doesn't.

Run with:
    python -m pytest tests/test_decompile_compact.py
    python tests/test_decompile_compact.py
"""

import os
import shutil
import subprocess
import sys
import time

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import maintenance  # noqa: E402


class _FakeAccess:
    """Stand-in for Access.Application. compiled=None: IsCompiled can't be read."""

    def __init__(self, compiled):
        self._compiled = compiled

    @property
    def IsCompiled(self):
        if self._compiled is None:
            raise OSError("IsCompiled not available")
        return self._compiled

    def CloseCurrentDatabase(self):
        pass

    def RunCommand(self, command):
        pass    # Access doesn't raise on a compile error either.

    def Quit(self, option=0):
        pass


class _FakeProcess:
    pid = 0

    def poll(self):
        return 0


@pytest.fixture
def decompile(monkeypatch, tmp_path):
    """Run the real tool function on a dummy file, with every call to Access faked."""
    db = tmp_path / "test.accdb"
    db.write_bytes(b"x" * 1000)

    def run(compiled):
        app = _FakeAccess(compiled)
        session = maintenance._Session
        monkeypatch.setattr(session, "connect", lambda *a, **k: app)
        monkeypatch.setattr(session, "reopen", lambda *a, **k: None)
        monkeypatch.setattr(session, "_detect_office_install", lambda *a, **k: None)
        monkeypatch.setattr(session, "_office_msaccess", sys.executable)
        for name in ("_app", "_pid", "_db_open", "_attached"):
            monkeypatch.setattr(session, name, getattr(session, name))
        monkeypatch.setattr(maintenance, "_list_msaccess_pids", lambda: set())
        monkeypatch.setattr(maintenance, "_press_shift_bypass", lambda *a: False)
        monkeypatch.setattr(maintenance, "_compact_with_watchdog",
                            lambda app, src, dst: shutil.copy(src, dst))
        monkeypatch.setattr(subprocess, "Popen", lambda *a, **k: _FakeProcess())
        monkeypatch.setattr(subprocess, "run", lambda *a, **k: None)
        monkeypatch.setattr(time, "sleep", lambda s: None)
        return maintenance.ac_decompile_compact(str(db))

    return run


def test_compiled_true(decompile):
    result = decompile(True)
    assert result["compiled"] is True
    assert "note" not in result


def test_compile_error_is_reported_and_still_compacts(decompile):
    result = decompile(False)
    assert result["compiled"] is False
    assert "access_compile_vba" in result["note"]
    assert result["status"] == "decompiled_and_compacted"


def test_unknown_compile_state_is_not_reported_as_compiled(decompile):
    assert decompile(None)["compiled"] is None


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
