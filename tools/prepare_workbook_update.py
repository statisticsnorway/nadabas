"""Prepare the 6.02.019 workbook update on a copy."""

import argparse
import hashlib
import shutil
import zipfile
from pathlib import Path

from tools import import_vba

BASE = "6F74863A94D30CF1AFDB843D978C40A0AF245383F783AD16039FFF533B9F3A65"
ROOT = Path(__file__).resolve().parents[1] / "vba"


def changed_components(project, sources):
    # Signed releases may predate changes across several related modules.
    # Compare the full project and leave form designers and references intact.
    existing = import_vba._project_components(project)
    actions = import_vba.plan_import(sources, existing)
    if any(a.operation != "replace-code" for a in actions):
        raise RuntimeError("Unexpected component layout in the signed template")
    names = {s.name.casefold() for s in sources}
    unexpected = [
        c.name
        for c in existing
        if c.component_type != 100 and c.name.casefold() not in names
    ]
    if unexpected:
        raise RuntimeError("Untracked VBA components: " + ", ".join(unexpected))
    normalize = import_vba._normalise_vba_identifier_case
    changed = []
    for action in actions:
        source = action.source
        module = project.VBComponents.Item(source.name).CodeModule
        actual = import_vba._code_module_text(module)
        if normalize(actual) != normalize(source.code.rstrip()):
            changed.append(action)
    return changed


def verify_saved(book, sources):
    project = import_vba._get_unprotected_project(book)
    changed = changed_components(project, sources)
    if changed:
        raise RuntimeError(
            "Saved VBA differs in " + ", ".join(a.source.name for a in changed)
        )
    if not book.IsAddin:
        raise RuntimeError("Expected an add-in")


def main():
    import win32com.client
    import win32process

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    template, output = args.template.resolve(), args.output.resolve()
    if hashlib.sha256(template.read_bytes()).hexdigest().upper() != BASE:
        raise ValueError("Expected the approved 6.02.018 workbook")
    if output.exists() or output.name != "NADABAS.xlam":
        raise ValueError("Choose a new NADABAS.xlam output")
    excel = win32com.client.DispatchEx("Excel.Application")
    if excel.Visible or excel.Workbooks.Count:
        raise RuntimeError("Expected a separate Excel process")
    book = None
    try:
        print(
            "Build Excel PID",
            win32process.GetWindowThreadProcessId(excel.Hwnd)[1],
            flush=True,
        )
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        if not args.dry_run:
            output.parent.mkdir(parents=True, exist_ok=True)
            with template.open("rb") as src, output.open("xb") as dest:
                shutil.copyfileobj(src, dest)
        book = import_vba._open_excel_workbook(
            excel, template if args.dry_run else output, read_only=args.dry_run
        )
        project = import_vba._get_unprotected_project(book)
        sources = import_vba.discover_sources(ROOT)
        actions = changed_components(project, sources)
        print("Checked", len(sources), "components. Changes:", len(actions), flush=True)
        print(", ".join(a.source.name for a in actions), flush=True)
        if args.dry_run:
            return
        import_vba._repair_and_validate_references(project)
        import_vba._apply_actions(project, actions)
        verify_saved(book, sources)
        book.Save()
        book.Close(False)
        book = None
        book = import_vba._open_excel_workbook(excel, output, read_only=True)
        verify_saved(book, sources)
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()
    with zipfile.ZipFile(template) as base, zipfile.ZipFile(output) as result:
        for part in ("customUI/customUI.xml", "customUI/customUI14.xml"):
            if base.read(part) != result.read(part):
                raise RuntimeError("Ribbon changed")
    print(
        "Verified all VBA components and both ribbons. Check the signature separately."
    )


if __name__ == "__main__":
    main()
