"""Build only the version change for the signed 6.02.016 to 6.02.017 trial."""

import argparse
import hashlib
import shutil
import zipfile
from pathlib import Path

from tools import import_vba

BASE = "404F970BA7DD61E674AE1CA9D0FD1C823EF3A78AE8EBF1A4154F4005C6EF2139"
ROOT = Path(__file__).resolve().parents[1] / "vba"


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
        raise ValueError("Expected the approved 6.02.016 workbook")
    if output.exists() or output.name != "NADABAS.xlam":
        raise ValueError("Choose a new NADABAS.xlam output")
    source = import_vba.parse_source(ROOT / "modules/InterfaceVersionUpdate.bas")
    expected = import_vba._normalise_vba_identifier_case(source.code.rstrip())
    previous = expected.replace('"6.02.017"', '"6.02.016"')
    if expected == previous:
        raise ValueError("Expected 6.02.017 source")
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
        print("Verified version-only change", flush=True)
        if args.dry_run:
            return
        import_vba._replace_component_code(component, source.code)
        book.Save()
        book.Close(False)
        book = None
        book = import_vba._open_excel_workbook(excel, output, read_only=True)
        project = import_vba._get_unprotected_project(book)
        for item in (
            source,
            import_vba.parse_source(ROOT / "modules/NativeUpdate.bas"),
        ):
            module = project.VBComponents.Item(item.name).CodeModule
            if normalize(import_vba._code_module_text(module)) != normalize(
                item.code.rstrip()
            ):
                raise RuntimeError("Unexpected saved VBA for " + item.name)
        if not book.IsAddin:
            raise RuntimeError("Expected an add-in")
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()
    with zipfile.ZipFile(template) as base, zipfile.ZipFile(output) as result:
        for part in ("customUI/customUI.xml", "customUI/customUI14.xml"):
            if base.read(part) != result.read(part):
                raise RuntimeError("Ribbon changed")
    print(
        "Verified 6.02.017, native button and both ribbons. Check the signature separately."
    )


if __name__ == "__main__":
    main()
