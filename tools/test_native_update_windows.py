"""Non-interactive checks of the update module in a new unsaved Excel workbook."""

import argparse
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
VBA = ROOT / "vba/modules"


def probe_code():
    source = (VBA / "InterfaceVersionUpdate.bas").read_text(encoding="utf-8-sig")
    bridge = (VBA / "NativeUpdate.bas").read_text(encoding="utf-8-sig")
    # Use synthetic locations and a launch recorder in an unsaved workbook.
    code = "Private addInName As String, fixture As String, accepted As Boolean\n"
    code += bridge.split("Option Private Module")[1]
    code = code.replace("ThisWorkbook.FullName", "addInName").replace(
        "ThisWorkbook.IsAddin", "True"
    )
    code = code.replace('Environ$("LOCALAPPDATA")', '"C:\\Fixture"')
    code = re.sub(r"(?m)^ {4}helper = .+$", "    helper = fixture", code)
    code = re.sub(
        r"(?m)^ {8}launched = ShellExecuteW.+$", "        accepted = True", code
    )
    code = re.sub(r"(?m)^ {4}If Not launched Then MsgBox.+$", "", code)
    code = re.sub(r"(?m)^Private Declare PtrSafe Function ShellExecuteW .+$", "", code)
    for function in ("NormalizeVersion", "CompareVersions", "ExtractJsonString"):
        code += (
            "\n"
            + re.search(
                rf"(?ms)^(?:Public|Private) Function {function}\(.*?^End Function",
                source,
            ).group(0)
            + "\n"
        )
    code += """
Public Function ReadTestTag(ByVal raw As String) As String
    ReadTestTag = NormalizeVersion(ExtractJsonString(raw, "tag_name"))
End Function

Public Function TestClick(ByVal name As String, ByVal path As String) As Boolean
    fixture = path
    addInName = name
    accepted = False
    CheckForUpdates
    TestClick = accepted
End Function
"""
    if any(
        word in code for word in ("ShellExecute", "MsgBox", "SaveSetting", "WinHttp")
    ):
        raise RuntimeError(
            "The probe must not launch a process, prompt, write settings or use HTTP."
        )
    return code


def check_versions(run):
    for raw, expected in [
        ("V.6.02.013", "6.02.013"),
        ("v.6.02.013", "6.02.013"),
        ("V6.02.013", "6.02.013"),
        ("v6.02.013", "6.02.013"),
        (" 6.02.013 ", "6.02.013"),
        ("V..6.02.013", ""),
        ("V.", ""),
        (".6.02.013", ""),
        ("6..02", ""),
        ("6.02.", ""),
        ("6.02.013-beta", ""),
        ("", ""),
    ]:
        result = run("ReadTestTag", '{"tag_name":"' + raw + '"}')
        if result != expected:
            raise ValueError((raw, result, expected))
    for version, delta in (("6.02.014", -1), ("6.02.013", 0), ("6.02.012", 1)):
        if run("CompareVersions", "V.6.02.013", version) != delta:
            raise RuntimeError("Version comparison failed")


def check_handoff(run, args, excel_path):
    regular = r"C:\Fixture\NADABAS\Excel\AddIn\NADABAS.xlam"
    migrated = r"C:\Fixture\NADABAS-Loader-Test\AddIn\NADABAS.xlam"
    if run(
        "TestClick",
        r"C:\Other\AddIn\NADABAS.xlam",
        str(args.signed_helper.resolve()),
    ):
        raise RuntimeError("Unrelated workbook matched the installation")
    if not run("TestClick", migrated, str(args.signed_helper.resolve())):
        raise RuntimeError("Migrated installation did not reach the handoff")
    print("12 tags, 3 comparisons and installation paths passed", flush=True)
    for path, expected in [
        (args.signed_helper, True),
        (args.unsigned_helper, False),
        (Path(excel_path) / "EXCEL.EXE", False),
    ]:
        if (
            not path.is_file()
            or bool(run("TestClick", regular, str(path.resolve()))) != expected
        ):
            raise RuntimeError("Unexpected publisher result for " + path.name)
    print(
        "Signed helper accepted, unsigned and unrelated publisher rejected",
        flush=True,
    )


def main():
    import win32com.client
    import win32process

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("signed_helper", type=Path)
    parser.add_argument("unsigned_helper", type=Path)
    args = parser.parse_args()
    code = probe_code()
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    if excel.Workbooks.Count or excel.Visible:
        raise RuntimeError("Expected a new, hidden Excel instance.")
    try:
        print(
            "Isolated Excel PID",
            win32process.GetWindowThreadProcessId(excel.Hwnd)[1],
            flush=True,
        )
        excel.AutomationSecurity = 3
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        book = excel.Workbooks.Add()
        component = book.VBProject.VBComponents.Add(1)
        component.Name = "UpdateProbe"
        component.CodeModule.AddFromString("Option Explicit\n" + code)

        def run(name, *args):
            return excel.Run(f"'{book.Name}'!UpdateProbe.{name}", *args)

        check_versions(run)
        check_handoff(run, args, excel.Path)
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()


if __name__ == "__main__":
    main()
