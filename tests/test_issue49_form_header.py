"""
Issue #49: access_create_form with has_header=true removed the Form Header when
the database's template form already had one, because RunCommand 36 is a toggle.

Pure Python: a fake Access, no COM server started.

    python -m pytest tests/test_issue49_form_header.py
"""

import os
import sys

import pytest

pythoncom = pytest.importorskip("pythoncom")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mcp_access import code, controls                                # noqa: E402


class FakeApp:
    """Access with a template form that does or doesn't have a header/footer."""

    def __init__(self, template_has_header):
        self.header = template_has_header
        self.toggles = 0
        self.DoCmd = self
        self._oleobj_ = self
        self.Name = "Form1"

    def CreateForm(self):
        return self

    def RunCommand(self, command):
        assert command == 36
        self.toggles += 1
        self.header = not self.header

    def GetIDsOfNames(self, lcid, name):
        assert name == "Section"
        return 1

    def Invoke(self, dispid, lcid, flags, want_result, index):
        if index in (1, 2) and not self.header:
            raise pythoncom.com_error(-2147352567, "Exception occurred.", None, None)
        return None

    def Save(self, *args):
        pass

    Close = Rename = Save


@pytest.fixture
def create(monkeypatch):
    def run(template_has_header, has_header):
        app = FakeApp(template_has_header)
        monkeypatch.setattr(code._Session, "connect", lambda *a, **k: app)
        monkeypatch.setattr(code, "_object_exists", lambda *a: False)
        monkeypatch.setattr(code, "invalidate_all_caches", lambda: None)
        monkeypatch.setattr("win32com.client.Dispatch", lambda raw: raw)
        return app, code.ac_create_form("db", "frmTest", has_header=has_header)
    return run


@pytest.mark.parametrize("template_has_header,has_header,toggles,expected", [
    (False, False, 0, False),
    (False, True, 1, True),
    (True, False, 0, True),      # comes from the template; used to report False
    (True, True, 0, True),       # used to be removed, and still report True
])
def test_header_after_create(create, template_has_header, has_header, toggles, expected):
    app, result = create(template_has_header, has_header)
    assert app.toggles == toggles
    assert app.header is expected
    assert result["has_header"] is expected
