"""Regression checks for building and validating signed Excel updates."""

from pathlib import Path
from types import SimpleNamespace

import pytest

from tools import import_vba
from tools import prepare_native_016
from tools import prepare_workbook_update as build
from tools import test_native_update_windows as probe


def test_native_module_keeps_its_name_and_compiler_check():
    sources, _, _ = prepare_native_016.source_inputs()
    native = next(s for s in sources if s.name == "NativeUpdate")
    assert native.code.splitlines()[0] == "Option Explicit"
    assert import_vba.plan_import([native], [])[0].operation == "create-code-component"
    assert "accepted = True" in probe.probe_code()


def test_probe_refuses_unexpected_launch_code(monkeypatch):
    original = Path.read_text

    def source(path, **kwargs):
        text = original(path, **kwargs)
        return text.replace(
            "        launched = ShellExecuteW", "  launched = ShellExecuteW"
        )

    monkeypatch.setattr(Path, "read_text", source)
    with pytest.raises(RuntimeError, match="must not launch"):
        probe.probe_code()


def test_release_checks_modules_beyond_the_version_and_ribbon(monkeypatch):
    source = import_vba.parse_source(build.ROOT / "modules/cmdSaveData_ExportData.bas")
    assert "PutColumnStrict WhereDat.colname, Trim$(WhereDat.value)" in source.code
    assert "Save cancelled. Check for partial changes." in source.code
    module = SimpleNamespace(CodeModule=source.code.rstrip())
    project = SimpleNamespace(VBComponents=SimpleNamespace(Item=lambda name: module))
    components = [import_vba.ExistingComponent(source.name, 1)]
    monkeypatch.setattr(import_vba, "_project_components", lambda _: components)
    monkeypatch.setattr(import_vba, "_code_module_text", lambda text: text)
    assert not build.changed_components(project, [source])
    module.CodeModule = module.CodeModule.replace("Trim$(", "Trim(")
    assert build.changed_components(project, [source])[0].source == source
    components.append(import_vba.ExistingComponent("UnexpectedCode", 1))
    with pytest.raises(RuntimeError, match="Untracked VBA"):
        build.changed_components(project, [source])
