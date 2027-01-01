"""
Pure-Python unit tests: the watchdog must see the messages of Access itself.

No COM / no Access needed.

VBA and the VBE use the standard Windows dialog (class '#32770'), but Access
shows its own messages in a 'NUIDialog'.  The watchdog did not know that class,
so access_decompile_compact waited forever on "Cannot Compile Project." when the
Access window belonged to the user and the code did not compile.

Run with:
    python -m pytest tests/test_access_message_dialog.py
    python tests/test_access_message_dialog.py
"""

import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

win32gui = pytest.importorskip("win32gui")
import win32process  # noqa: E402

from mcp_access import vba_exec  # noqa: E402

PID = 100
WM_CLOSE = 0x0010


@pytest.fixture
def windows(monkeypatch):
    """Fake windows: hwnd -> (class, title, pid, visible)."""
    wins = {}
    posted = []
    monkeypatch.setattr(win32gui, "EnumWindows", lambda cb, extra: [cb(h, extra) for h in wins])
    monkeypatch.setattr(win32gui, "EnumChildWindows", lambda h, cb, extra: None)
    monkeypatch.setattr(win32gui, "IsWindow", lambda h: h in wins)
    monkeypatch.setattr(win32gui, "GetClassName", lambda h: wins[h][0])
    monkeypatch.setattr(win32gui, "GetWindowText", lambda h: wins[h][1])
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda h: (1, wins[h][2]))
    monkeypatch.setattr(win32gui, "IsWindowVisible", lambda h: wins[h][3])
    monkeypatch.setattr(win32gui, "PostMessage", lambda h, msg, w, l: posted.append((h, msg)))
    return wins, posted


@pytest.mark.parametrize("cls", ["#32770", "NUIDialog"])
def test_both_kinds_of_dialog_are_closed(windows, cls):
    wins, posted = windows
    wins[1] = ("OMain", "Access - sample", PID, True)
    wins[2] = (cls, "Microsoft Access", PID, True)
    assert vba_exec._dismiss_dialogs_by_pid(PID) is True
    assert posted == [(2, WM_CLOSE)]


def test_other_windows_are_left_alone(windows):
    wins, posted = windows
    wins[1] = ("OMain", "Access - sample", PID, True)
    wins[2] = ("NUIDialog", "Microsoft Access", PID + 1, True)     # another process
    wins[3] = ("NUIDialog", "Microsoft Access", PID, False)        # not visible
    assert vba_exec._dismiss_dialogs_by_pid(PID) is False
    assert posted == []


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
