"""Build the original native update button from the immutable 6.02.015 workbook copy."""

import argparse
import hashlib
import shutil
import zipfile
from pathlib import Path

from tools import apply_office_ui
from tools import import_vba

BASE = "B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F"
ROOT = Path(__file__).resolve().parents[1] / "vba"


def source_inputs():
    sources = [
        import_vba.parse_source(ROOT / "modules" / (name + ".bas"))
        for name in ("InterfaceVersionUpdate", "NativeUpdate")
    ]
    (row,) = [
        r
        for r in apply_office_ui.read_resource_rows(ROOT / "resources/office-ui.csv")
        if r.key == "NativeUpdateUnavailable"
    ]
    values = (
        row.key,
        row.control,
        row.english,
        row.french,
        row.portuguese,
        row.indonesian,
    )
    return sources, row, values


def verify_saved(book, sources, sheet_name, index, values):
    project = import_vba._get_unprotected_project(book)
    for source in sources:
        module = project.VBComponents.Item(source.name).CodeModule
        actual = import_vba._code_module_text(module)
        normalize = import_vba._normalise_vba_identifier_case
        if normalize(actual.rstrip()) != normalize(source.code.rstrip()):
            raise RuntimeError("Saved VBA differs in " + source.name)
    sheet = book.Worksheets(sheet_name)
    for col, value in enumerate(values, 1):
        if (sheet.Cells(index, col).Value2 or "") != value:
            raise RuntimeError("Language data changed")
    if not book.IsAddin:
        raise RuntimeError("Expected an Excel add-in")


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
        raise ValueError("Expected the approved 6.02.015 workbook")
    if output.exists() or output.name != "NADABAS.xlam":
        raise ValueError("Choose a new NADABAS.xlam output")
    sources, row, values = source_inputs()
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    if excel.Visible or excel.Workbooks.Count:
        raise RuntimeError("Expected a separate Excel process")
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
        actions = import_vba.plan_import(
            sources, import_vba._project_components(project)
        )
        print([(a.operation, a.source.name) for a in actions], flush=True)
        if [a.operation for a in actions] != ["replace-code", "create-code-component"]:
            raise RuntimeError("Unexpected template components")
        if args.dry_run:
            return
        import_vba._repair_and_validate_references(project)
        import_vba._apply_actions(project, actions)
        sheet = book.Worksheets(row.sheet)
        index = apply_office_ui._resource_row_number(sheet, row)
        for col, value in enumerate(values, 1):
            sheet.Cells(index, col).Value2 = value
        book.Save()
        book.Close(False)
        book = None
        book = import_vba._open_excel_workbook(excel, output, read_only=True)
        verify_saved(book, sources, row.sheet, index, values)
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()
    with zipfile.ZipFile(template) as base, zipfile.ZipFile(output) as result:
        for part in ("customUI/customUI.xml", "customUI/customUI14.xml"):
            if base.read(part) != result.read(part):
                raise RuntimeError("Ribbon changed")
    print(
        "Verified saved modules, language row and both ribbons. Verify signing separately."
    )


if __name__ == "__main__":
    main()
