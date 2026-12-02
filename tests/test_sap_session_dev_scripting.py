import json
from types import SimpleNamespace

import sap_session


def _target(system_name: str) -> sap_session.SapTarget:
    return sap_session.SapTarget("", system_name, "host", "00", "100", "user", "pass", "PT", "saplogon.exe")


def test_dev_scripting_uses_isolated_rfc_python(monkeypatch):
    monkeypatch.setattr(sap_session.Path, "exists", lambda _path: True)
    seen = {}

    def fake_run(command, **kwargs):
        seen["command"] = command
        return SimpleNamespace(returncode=0, stdout=json.dumps({"ok": True, "after": "TRUE"}))

    monkeypatch.setattr(sap_session.subprocess, "run", fake_run)
    sap_session._ensure_dev_gui_scripting_via_rfc(_target("S4D"))

    assert seen["command"][-3:] == ["sap_rfc.sap_gui_scripting_cli", "--environment", "DEV"]


def test_non_dev_does_not_change_scripting(monkeypatch):
    monkeypatch.setattr(sap_session.subprocess, "run", lambda *_args, **_kwargs: (_ for _ in ()).throw(AssertionError()))
    sap_session._ensure_dev_gui_scripting_via_rfc(_target("S4Q"))
