import json
import re
import unittest
from contextlib import redirect_stderr
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path

from tools.scan_vba_security import Approval
from tools.scan_vba_security import _fails
from tools.scan_vba_security import load_approvals
from tools.scan_vba_security import main
from tools.scan_vba_security import mask_vba_strings
from tools.scan_vba_security import scan_text
from tools.scan_vba_security import scan_tree
from tools.scan_vba_security import strip_vba_comment


class ScanVbaSecurityTests(unittest.TestCase):
    def test_comments_do_not_create_findings(self):
        source = """\
' kill dropbox does save the commandline
vbOKOnly       'Not able to kill dropbox
Rem Shell "cmd.exe"
x = 1: Rem Kill target
"""

        self.assertEqual(scan_text("vba/modules/BatchRun.bas", source), [])

    def test_apostrophe_inside_string_is_preserved(self):
        line = "message = \"Bob's file\" ' ordinary comment"

        self.assertEqual(strip_vba_comment(line), 'message = "Bob\'s file"')

    def test_security_words_inside_an_ordinary_string_are_masked(self):
        source = 'Caption = "Use Shell or SendKeys"'

        self.assertEqual(scan_text("vba/forms/Dialog.frm", source), [])
        self.assertNotIn("Shell", mask_vba_strings(source))

    def test_real_file_delete_is_an_error(self):
        findings = scan_text(
            "vba/modules/InstallMeAsAddin.bas",
            "    Kill AI.FullName ' replace the installed add-in",
        )

        self.assertEqual(len(findings), 1)
        self.assertEqual(findings[0].rule_id, "file-delete")
        self.assertEqual(findings[0].severity, "error")
        self.assertEqual(findings[0].code, "Kill AI.FullName")

    def test_inline_file_delete_is_an_error(self):
        findings = scan_text(
            "vba/modules/Example.bas", "If obsolete Then Kill targetPath"
        )

        self.assertEqual([finding.rule_id for finding in findings], ["file-delete"])

    def test_wmi_process_operations_are_detected(self):
        source = r"""\
Set objServices = GetObject("winmgmts:\\.\root\cimv2")
Set processes = objServices.ExecQuery("Select * from Win32_Process")
For Each process In processes
    process.Terminate
Next
objServices.Create("dropbox.exe"), Null, Null, processId
"""

        findings = scan_text("vba/modules/DropBoxINterface.bas", source)
        rule_ids = {finding.rule_id for finding in findings}

        self.assertEqual(
            rule_ids,
            {
                "wmi-connection",
                "wmi-query",
                "process-terminate",
                "wmi-process-create",
            },
        )

    def test_native_declaration_is_info_not_shell_execute(self):
        source = (
            'Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" '
            'Alias "ShellExecuteA" () As Long\n'
        )

        findings = scan_text("vba/classes/Example.cls", source)

        self.assertEqual([finding.rule_id for finding in findings], ["native-api"])
        self.assertEqual(findings[0].severity, "info")

    def test_shell_execute_call_is_a_warning(self):
        findings = scan_text(
            "vba/forms/frmOpenDocuments.frm",
            'result = ShellExecute(0, "open", file, vbNullString, path, 1)',
        )

        self.assertEqual([finding.rule_id for finding in findings], ["shell-execute"])
        self.assertEqual(findings[0].severity, "warning")

    def test_approval_is_limited_to_path_rule_and_line_shape(self):
        approval = Approval(
            path_glob="vba/modules/InstallMeAsAddin.bas",
            rule_id="file-delete",
            line_regex=re.compile(r"^\s*Kill\s+AI\.FullName$", re.IGNORECASE),
            reason="The installer replaces only the selected NADABAS add-in.",
        )

        approved = scan_text(
            "vba/modules/InstallMeAsAddin.bas",
            "Kill AI.FullName",
            approvals=(approval,),
        )[0]
        other_line = scan_text(
            "vba/modules/InstallMeAsAddin.bas",
            "Kill userSelectedPath",
            approvals=(approval,),
        )[0]
        other_path = scan_text(
            "vba/modules/Other.bas", "Kill AI.FullName", approvals=(approval,)
        )[0]

        self.assertTrue(approved.approved)
        self.assertFalse(other_line.approved)
        self.assertFalse(other_path.approved)

    def test_fail_threshold_ignores_approved_findings(self):
        info = scan_text("vba/classes/Example.cls", 'Declare Function Beep Lib "x" ()')[
            0
        ]
        warning = scan_text("vba/modules/Example.bas", 'SendKeys "x"')[0]
        error = scan_text("vba/modules/Example.bas", "Kill target")[0]

        self.assertFalse(_fails([info, warning], "error"))
        self.assertTrue(_fails([info, warning], "warning"))
        self.assertTrue(_fails([error], "error"))
        self.assertFalse(_fails([error], "never"))

    def test_auto_open_is_reported_as_warning(self):
        findings = scan_text("vba/modules/AutoOpenClose.bas", "Public Sub Auto_Open()")

        self.assertEqual([finding.rule_id for finding in findings], ["auto-execution"])

    def test_invalid_root_returns_usage_error(self):
        stdout = StringIO()
        stderr = StringIO()

        with redirect_stdout(stdout), redirect_stderr(stderr):
            exit_code = main(["directory-that-does-not-exist"])

        self.assertEqual(exit_code, 2)
        self.assertIn("does not exist", stderr.getvalue())


class PasswordRuleTests(unittest.TestCase):
    def test_embedded_passwords_fail_without_disclosing_their_value(self):
        cases = (
            'book.Password = "fixture-value"',
            'Workbooks.Open filename:=path, _\n     Password:="fixture-value"',
            'book.SaveAs target, 51, "fixture-value"',
            'Workbooks.Open(path, 0, False, , "fixture-value")',
            'book.SaveAs target, 51, , "fixture-value"',
            'sheet.Protect "fixture-value"',
            'Const code As String = "fixture-value"\nbook.Password = code',
            'value = "fixture-value"\nbook.Password = value',
            'value = "fixture-value": book.SaveAs target, 51, value',
            'Private Const dbPassword As String = "fixture-value"',
            'conn = "Provider=example;PWD=fixture-value;"',
            'book.Password = "fixture-value": Kill tempFile',
        )
        for code in cases:
            with self.subTest(code=code):
                findings = scan_text("vba/example.bas", code)
                self.assertTrue(_fails(findings, "error"))
                self.assertIn("hardcoded-password", [f.rule_id for f in findings])
                self.assertNotIn("fixture-value", repr(findings))
        self.assertEqual(scan_text("test.bas", cases[1])[0].line, 1)

    def test_user_input_and_non_credentials_are_allowed(self):
        for code in (
            "book.Password = chosen",
            'value = "display text"\nvalue = userEntry\nbook.Password = value',
            'Sub A()\nvalue = "display text"\nEnd Sub\nSub B()\nbook.Password = value\nEnd Sub',
            'book.Password = ""',
            "file.SaveAs name, FileFormat:=51, Password:=chosen",
            "Workbooks.Open Filename:=path, UpdateLinks:=0",
            'conn = "Password=" & userEntry',
            'lbl.Caption = "New password"',
            '\' Password:="example"',
            'MsgBox "Workbook.Password = ""example"""',
            'form.PasswordChar = "*"',
            "ws.Protect Contents:=True",
        ):
            with self.subTest(code=code):
                self.assertFalse(_fails(scan_text("example.frm", code), "error"))


class ApprovalFileTests(unittest.TestCase):
    def test_repository_approvals_cover_all_reviewed_errors(self):
        approvals = load_approvals(Path("tools/vba-security-approvals.json"))

        findings, scanned_files = scan_tree(Path("vba"), approvals=approvals)
        unapproved_errors = [
            finding
            for finding in findings
            if finding.severity == "error" and not finding.approved
        ]
        approved = [finding for finding in findings if finding.approved]

        self.assertGreater(scanned_files, 0)
        self.assertEqual(unapproved_errors, [])
        self.assertEqual(
            {(finding.path, finding.rule_id) for finding in approved},
            {
                (
                    "vba/classes/clsImportMaster.cls",
                    "file-delete",
                ),
                (
                    "vba/modules/DropBoxINterface.bas",
                    "process-terminate",
                ),
                ("vba/modules/InstallMeAsAddin.bas", "file-delete"),
            },
        )

    def test_approval_file_requires_a_reason(self):
        path = Path("approval-without-reason.json")
        payload = {
            "approvals": [
                {
                    "path": "vba/modules/Example.bas",
                    "rule_id": "file-delete",
                    "line_regex": "Kill target",
                    "reason": "",
                }
            ]
        }

        # Mock a Path read without creating files in the test environment.
        class MemoryPath:
            def read_text(self, encoding):
                self.encoding = encoding
                return json.dumps(payload)

            def __str__(self):
                return str(path)

        with self.assertRaisesRegex(ValueError, "non-empty reason"):
            load_approvals(MemoryPath())

    def test_approval_file_rejects_wildcard_paths(self):
        payload = {
            "approvals": [
                {
                    "path": "vba/**/*.bas",
                    "rule_id": "file-delete",
                    "line_regex": "Kill target",
                    "reason": "Too broad",
                }
            ]
        }

        class MemoryPath:
            def read_text(self, encoding):
                return json.dumps(payload)

            def __str__(self):
                return "broad-approval.json"

        with self.assertRaisesRegex(ValueError, "exact file"):
            load_approvals(MemoryPath())


if __name__ == "__main__":
    unittest.main()
