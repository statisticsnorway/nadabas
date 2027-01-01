"""Prepare the version and About date of a signed workbook update on a copy."""

import argparse
import hashlib
import shutil
import zipfile
from pathlib import Path

from tools import import_vba

BASE = "34756EF3706C6EB40C1B5F6CCF81F673376508289AB842C165D9FE03FF846A30"
ROOT = Path(__file__).resolve().parents[1] / "vba"


def previous_module(code):
    if code.count('"6.02.018"') != 1 or code.count('"2027-01-01"') != 1:
        raise ValueError("Expected the reviewed 6.02.018 declarations")
    return code.replace('"6.02.018"', '"6.02.017"').replace(
        '"2027-01-01"', '"2026-12-30"'
    )


def verify_saved(book, source):
    project = import_vba._get_unprotected_project(book)
    normalize = import_vba._normalise_vba_identifier_case
    for item in (source, import_vba.parse_source(ROOT / "modules/NativeUpdate.bas")):
        module = project.VBComponents.Item(item.name).CodeModule
        if normalize(import_vba._code_module_text(module)) != normalize(
            item.code.rstrip()
        ):
            raise RuntimeError("Unexpected saved VBA for " + item.name)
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
        raise ValueError("Expected the approved 6.02.017 workbook")
    if output.exists() or output.name != "NADABAS.xlam":
        raise ValueError("Choose a new NADABAS.xlam output")
    source = import_vba.parse_source(ROOT / "modules/InterfaceVersionUpdate.bas")
    expected = import_vba._normalise_vba_identifier_case(source.code.rstrip())
    previous = previous_module(expected)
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
        component = project.VBComponents.Item(source.name)
        normalize = import_vba._normalise_vba_identifier_case
        if normalize(import_vba._code_module_text(component.CodeModule)) != previous:
            raise RuntimeError("Unexpected differences from the signed workbook")
        print("Verified version and About date change", flush=True)
        if args.dry_run:
            return
        import_vba._replace_component_code(component, source.code)
        book.Save()
        book.Close(False)
        book = None
        book = import_vba._open_excel_workbook(excel, output, read_only=True)
        verify_saved(book, source)
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()
    with zipfile.ZipFile(template) as base, zipfile.ZipFile(output) as result:
        for part in ("customUI/customUI.xml", "customUI/customUI14.xml"):
            if base.read(part) != result.read(part):
                raise RuntimeError("Ribbon changed")
    print(
        "Verified 6.02.018, update button and both ribbons. Check the signature separately."
    )


if __name__ == "__main__":
    main()
