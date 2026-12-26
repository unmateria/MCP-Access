"""Issue #46: the global dialog watchdog must leave the user's dialogs alone.

It may only dismiss while one of our calls is running, in launched instances as
well as attached ones.  No COM / no Access needed; the clock is simulated.
"""

import asyncio
import threading
from types import SimpleNamespace

import pytest

from mcp_access import core, dispatcher, server, vba_exec

_Session = core._Session


@pytest.fixture(autouse=True)
def idle_session(monkeypatch):
    monkeypatch.setattr(_Session, "_tool_started", None)


def _seconds_until_dismissal(monkeypatch, attached, tool_started, seconds=20):
    """Run the watchdog loop over simulated time with one dialog always open."""
    clock = SimpleNamespace(now=0.0)
    dismissed = []

    class FakeEvent:
        def wait(self, timeout):
            clock.now += timeout
            return bool(dismissed) or clock.now > seconds

        def set(self):
            pass

    class InlineThread:
        def __init__(self, target, **_kwargs):
            self.start = target

    monkeypatch.setattr(core, "threading",
                        SimpleNamespace(Event=FakeEvent, Thread=InlineThread))
    monkeypatch.setattr(core, "time", SimpleNamespace(monotonic=lambda: clock.now))
    monkeypatch.setattr(vba_exec, "_find_dialog_hwnds_by_pid", lambda pid: [42])
    monkeypatch.setattr(vba_exec, "_dismiss_dialogs_by_pid",
                        lambda pid: dismissed.append(clock.now))
    for name, value in (("_pid", 1234), ("_attached", attached),
                        ("_wd_stop", None), ("_wd_thread", None),
                        ("_tool_started", tool_started)):
        monkeypatch.setattr(_Session, name, value)

    _Session._start_dialog_watchdog()
    return dismissed[0] if dismissed else None


@pytest.mark.parametrize("attached", [False, True])
def test_idle_session_never_dismisses(monkeypatch, attached):
    assert _seconds_until_dismissal(monkeypatch, attached, None) is None


@pytest.mark.parametrize("attached, grace", [(False, 3.0), (True, 5.0)])
def test_dialog_blocking_a_call_is_dismissed_after_the_grace(
    monkeypatch, attached, grace,
):
    elapsed = _seconds_until_dismissal(monkeypatch, attached, 0.0)
    assert grace <= elapsed <= grace + 1


def test_overlapping_calls_keep_their_own_marker(monkeypatch):
    first_returned = threading.Event()
    markers = []

    def list_objects(db_path, _object_type):
        if db_path == "second":
            # Long enough for the event loop to finish the first call.
            assert first_returned.wait(5)
        markers.append(_Session._tool_started)
        return []

    monkeypatch.setattr(dispatcher, "ac_list_objects", list_objects)

    async def run():
        async def first():
            await server.call_tool("access_list_objects", {"db_path": "first"})
            first_returned.set()

        await asyncio.gather(
            first(),
            server.call_tool("access_list_objects", {"db_path": "second"}),
        )

    asyncio.run(run())

    assert len(markers) == 2
    assert None not in markers
    assert _Session._tool_started is None


def test_marker_is_cleared_when_a_tool_fails(monkeypatch):
    def fail(*_args):
        raise RuntimeError("boom")

    monkeypatch.setattr(dispatcher, "ac_list_objects", fail)
    assert "boom" in dispatcher.call_tool_sync("access_list_objects", {"db_path": "x"})
    assert _Session._tool_started is None


def test_shutdown_is_marked_so_a_dialog_blocking_quit_is_dismissed(monkeypatch):
    import pythoncom

    seen = []
    monkeypatch.setattr(core, "_com_thread_state", SimpleNamespace(initialized=True))
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: None)
    monkeypatch.setattr(_Session, "quit", lambda: seen.append(_Session._tool_started))

    core.shutdown_com_thread()

    assert seen and seen[0] is not None
    assert _Session._tool_started is None
