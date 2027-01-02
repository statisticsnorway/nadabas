"""Static, review-oriented security scanner for exported VBA source files.

The scanner is intentionally conservative: it identifies operations that need
human review, not whether the surrounding business logic is malicious.  Rules
have severities so CI can fail on errors while still reporting warnings and
informational findings.
"""

from __future__ import annotations

import argparse
import fnmatch
import json
import re
import sys
from dataclasses import asdict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from typing import Sequence

VBA_EXTENSIONS = {".bas", ".cls", ".frm"}
SEVERITY_RANK = {"info": 1, "warning": 2, "error": 3}


@dataclass(frozen=True)
class Rule:
    """One security-relevant VBA pattern."""

    rule_id: str
    severity: str
    message: str
    pattern: re.Pattern[str]
    required_context: str | None = None
    inspect_strings: bool = False


@dataclass(frozen=True)
class Approval:
    """A narrow, documented exception for one rule and one line shape."""

    path_glob: str
    rule_id: str
    line_regex: re.Pattern[str]
    reason: str


@dataclass(frozen=True)
class Finding:
    """A rule match in one source line."""

    path: str
    line: int
    rule_id: str
    severity: str
    message: str
    code: str
    approved: bool = False
    approval_reason: str | None = None


RULES = (
    Rule(
        "process-shell",
        "error",
        "Starts an external command through VBA Shell.",
        re.compile(
            r"^(?!\s*(?:(?:Public|Private|Friend)\s+)?(?:Sub|Function)\s+Shell\b)"
            r".*\bShell\b\s*(?:\(|\s)",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "wscript-shell",
        "error",
        "Creates WScript.Shell, which can execute commands and modify the registry.",
        re.compile(r"\bCreateObject\s*\(\s*\"WScript\.Shell\"", re.IGNORECASE),
        inspect_strings=True,
    ),
    Rule(
        "command-interpreter",
        "error",
        "References a command or script interpreter.",
        re.compile(
            r"\b(?:powershell(?:\.exe)?|pwsh(?:\.exe)?|cmd\.exe|wscript\.exe|cscript\.exe)\b",
            re.IGNORECASE,
        ),
        inspect_strings=True,
    ),
    Rule(
        "process-terminate",
        "error",
        "Terminates a process through an object API.",
        re.compile(r"\.\s*Terminate\b", re.IGNORECASE),
    ),
    Rule(
        "url-download",
        "error",
        "Downloads content through URLDownloadToFile.",
        re.compile(
            r"^(?!\s*(?:(?:Private|Public)\s+)?Declare\b)"
            r".*\bURLDownloadToFile(?:A|W)?\b",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "file-delete",
        "error",
        "Deletes a file.",
        re.compile(
            r"(?:^|:\s*|\bThen\s+)\s*(?:Kill|RmDir)\s+|\.\s*DeleteFile\b",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "send-keys",
        "warning",
        "Sends synthetic keyboard input.",
        re.compile(r"\bSendKeys\b", re.IGNORECASE),
    ),
    Rule(
        "shell-execute",
        "warning",
        "Opens a file or URL through the operating-system shell.",
        re.compile(
            r"^(?!\s*(?:(?:Private|Public)\s+)?Declare\b).*\bShellExecute[AW]?\b",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "wmi-connection",
        "warning",
        "Connects to Windows Management Instrumentation (WMI).",
        re.compile(r"\b(?:GetObject|CreateObject)\s*\(\s*\"winmgmts:", re.IGNORECASE),
        inspect_strings=True,
    ),
    Rule(
        "wmi-process-create",
        "warning",
        "Creates a process through WMI.",
        re.compile(r"\.\s*Create\s*\(", re.IGNORECASE),
        required_context="wmi-process",
    ),
    Rule(
        "filesystem-object",
        "warning",
        "Creates or references Scripting.FileSystemObject.",
        re.compile(r"\bScripting\.FileSystemObject\b", re.IGNORECASE),
        inspect_strings=True,
    ),
    Rule(
        "http-client",
        "warning",
        "Creates or references an HTTP client.",
        re.compile(r"\b(?:WinHttp\.WinHttpRequest|MSXML2\.XMLHTTP)\b", re.IGNORECASE),
        inspect_strings=True,
    ),
    Rule(
        "adodb-stream",
        "warning",
        "Uses ADODB.Stream, which can write downloaded or binary content.",
        re.compile(r"\bADODB\.Stream\b", re.IGNORECASE),
        inspect_strings=True,
    ),
    Rule(
        "file-copy",
        "warning",
        "Copies a file.",
        re.compile(r"^\s*FileCopy\b", re.IGNORECASE),
    ),
    Rule(
        "file-write",
        "warning",
        "Opens a file for writing.",
        re.compile(r"^\s*Open\s+.+\s+For\s+(?:Output|Append|Binary)\b", re.IGNORECASE),
    ),
    Rule(
        "auto-execution",
        "warning",
        "Runs automatically when an Office document opens or closes.",
        re.compile(
            r"^\s*(?:(?:Public|Private|Friend)\s+)?Sub\s+"
            r"(?:Auto_Open|Auto_Close|Workbook_Open|Workbook_BeforeClose)\b",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "native-api",
        "info",
        "Declares a native operating-system API.",
        re.compile(
            r"^\s*(?:(?:Private|Public)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\b",
            re.IGNORECASE,
        ),
    ),
    Rule(
        "environment-read",
        "info",
        "Reads an environment variable.",
        re.compile(r"\bEnviron\$?\s*\(", re.IGNORECASE),
    ),
    Rule(
        "wmi-query",
        "info",
        "Executes a WMI query.",
        re.compile(r"\.\s*ExecQuery\b", re.IGNORECASE),
    ),
    Rule(
        "directory-create",
        "info",
        "Creates a directory.",
        re.compile(r"^\s*MkDir\b", re.IGNORECASE),
    ),
)


def _is_rem_comment(line: str, index: int) -> bool:
    if line[index : index + 3].casefold() != "rem":
        return False
    previous = line[:index].rstrip()
    following = line[index + 3 : index + 4]
    return (not previous or previous.endswith(":")) and (
        not following or following.isspace()
    )


def strip_vba_comment(line: str) -> str:
    """Remove a VBA apostrophe or ``Rem`` comment while preserving strings."""

    result: list[str] = []
    in_string = False
    index = 0
    while index < len(line):
        if not in_string and _is_rem_comment(line, index):
            break
        char = line[index]
        if char == '"':
            result.append(char)
            if in_string and index + 1 < len(line) and line[index + 1] == '"':
                result.append('"')
                index += 2
                continue
            in_string = not in_string
        elif char == "'" and not in_string:
            break
        else:
            result.append(char)
        index += 1
    return "".join(result).rstrip()


def mask_vba_strings(code: str) -> str:
    """Mask string contents so identifiers in captions/text are not scanned."""

    result: list[str] = []
    in_string = False
    index = 0
    while index < len(code):
        char = code[index]
        if char == '"':
            result.append(char)
            if in_string and index + 1 < len(code) and code[index + 1] == '"':
                result.append(" ")
                index += 2
                continue
            in_string = not in_string
        else:
            result.append(" " if in_string else char)
        index += 1
    return "".join(result)


def _source_context(code_lines: Sequence[str]) -> set[str]:
    combined = "\n".join(code_lines).casefold()
    context: set[str] = set()
    if "winmgmts:" in combined and "win32_process" in combined:
        context.add("wmi-process")
    return context


def _approval_for(
    path: str, rule_id: str, code: str, approvals: Iterable[Approval]
) -> Approval | None:
    normalised = path.replace("\\", "/")
    for approval in approvals:
        if (
            approval.rule_id == rule_id
            and fnmatch.fnmatch(normalised, approval.path_glob)
            and approval.line_regex.search(code)
        ):
            return approval
    return None


_VBA_LITERAL = re.compile(r'"(?:[^"]|"")*"')
_PASSWORD_FIELD = re.compile(
    r"\b(?:\w*passw(?:ord(?:value|text)?|d)|pwd|passphrase)\$?(?:\s+As\s+String)?\s*:?=\s*",
    re.IGNORECASE,
)
_CONST = re.compile(r"\bConst\s+([a-z_]\w*)\$?(?:\s+As\s+String)?\s*=\s*", re.I)
_CONNECTION_PASSWORD = re.compile(r"(?:^|;)\s*(?:password|pwd)\s*=\s*[^;\s]", re.I)
_EXCEL_CALL = re.compile(
    r"\bWorkbooks\s*\.\s*Open\b|\.\s*(SaveAs|Unprotect|Protect)\b", re.I
)


_LITERAL_TOKEN = "~literal~"
_EXCEL_PASSWORD_SLOTS = {
    "open": (4, 5),
    "saveas": (2, 3),
    "protect": (0,),
    "unprotect": (0,),
}
_PROCEDURE = re.compile(
    r"^\s*(?:(?:Public|Private|Friend|Static|End)\s+)*(?:Sub|Function|Property)\b", re.I
)
_ASSIGNMENT = re.compile(r"^\s*(?:Let\s+)?([a-z_]\w*)\$?\s*=\s*(.*)$", re.I)


def _logical_statements(lines: Sequence[str]) -> Iterable[tuple[int, str]]:
    parts: list[str] = []
    first = 1
    for lineno, line in enumerate(lines, 1):
        if not parts:
            first = lineno
        if line.endswith(" _"):
            parts.append(line[:-2])
            continue
        parts.append(line)
        yield first, " ".join(parts)
        parts.clear()


def _tokenize_literals(statement: str) -> tuple[str, bool]:
    # Keep separators inside a string distinct from VBA argument separators.
    has_connection_password = False

    def token(match: re.Match) -> str:
        nonlocal has_connection_password
        literal = match.group()[1:-1]
        if _CONNECTION_PASSWORD.search(literal):
            has_connection_password = True
        return _LITERAL_TOKEN if literal else "~empty~"

    code = _VBA_LITERAL.sub(token, statement)
    return code, has_connection_password


def _fixed_value(expression: str, names: set[str]) -> bool:
    value = expression.lstrip(" (\t")
    name = re.match(r"[A-Za-z_]\w*", value)
    return value.startswith(_LITERAL_TOKEN) or bool(
        name and name[0].casefold() in names
    )


def _excel_arguments(args: str) -> Iterable[str]:
    args = args.lstrip().removeprefix("(")
    depth = 0
    start = 0
    for idx, char in enumerate(args + ","):
        if char == "(":
            depth += 1
        elif char == ")":
            if depth == 0:
                yield args[start:idx]
                return
            depth -= 1
        elif char == "," and depth == 0:
            yield args[start:idx]
            start = idx + 1


def _uses_fixed_password(code: str, names: set[str]) -> bool:
    if any(
        _fixed_value(code[m.end() :], names) for m in _PASSWORD_FIELD.finditer(code)
    ):
        return True
    for call in _EXCEL_CALL.finditer(code):
        slots = _EXCEL_PASSWORD_SLOTS[(call[1] or "open").casefold()]
        for pos, arg in enumerate(_excel_arguments(code[call.end() :])):
            if pos > slots[-1]:
                break
            if pos in slots and _fixed_value(arg, names):
                return True
    return False


def _password_lines(lines: Sequence[str]) -> set[int]:
    """Identify literal credentials in VBA without including their values."""
    constants: set[str] = set()
    findings: set[int] = set()
    statements: list[tuple[int, str]] = []
    for first, statement in _logical_statements(lines):
        code, has_connection_password = _tokenize_literals(statement)
        if has_connection_password:
            findings.add(first)
        constants.update(
            m[1].casefold()
            for m in _CONST.finditer(code)
            if code[m.end() :].lstrip().startswith(_LITERAL_TOKEN)
        )
        statements.extend((first, part) for part in re.split(r":(?!=)", code))

    aliases: set[str] = set()
    for first, code in statements:
        if _PROCEDURE.match(code):
            aliases.clear()
        assignment = _ASSIGNMENT.match(code)
        if assignment:
            key = assignment[1].casefold()
            if _fixed_value(assignment[2], constants | aliases):
                aliases.add(key)
            else:
                aliases.discard(key)
        if _uses_fixed_password(code, constants | aliases):
            findings.add(first)
    return findings


def _matches_rule(rule: Rule, context: set[str], code: str, masked_code: str) -> bool:
    if rule.required_context and rule.required_context not in context:
        return False
    return (
        rule.pattern.search(code if rule.inspect_strings else masked_code) is not None
    )


def scan_text(
    path: str | Path,
    text: str,
    *,
    approvals: Iterable[Approval] = (),
    rules: Sequence[Rule] = RULES,
) -> list[Finding]:
    """Scan VBA text and return deterministic, structured findings."""

    display_path = str(path).replace("\\", "/")
    original_lines = text.splitlines()
    code_lines = [strip_vba_comment(line) for line in original_lines]
    masked_lines = [mask_vba_strings(line) for line in code_lines]
    context = _source_context(code_lines)
    findings = [
        Finding(
            display_path,
            line,
            "hardcoded-password",
            "error",
            "A password is embedded in VBA source.",
            "[redacted]",
        )
        for line in sorted(_password_lines(code_lines))
    ]

    for line_number, (code, masked_code) in enumerate(
        zip(code_lines, masked_lines), start=1
    ):
        if not code.strip():
            continue
        for rule in rules:
            if not _matches_rule(rule, context, code, masked_code):
                continue
            approval = _approval_for(display_path, rule.rule_id, code, approvals)
            findings.append(
                Finding(
                    path=display_path,
                    line=line_number,
                    rule_id=rule.rule_id,
                    severity=rule.severity,
                    message=rule.message,
                    code=_VBA_LITERAL.sub('"[redacted]"', code.strip()),
                    approved=approval is not None,
                    approval_reason=approval.reason if approval else None,
                )
            )
    return findings


def _read_vba_text(path: Path) -> str:
    data = path.read_bytes()
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise UnicodeError(f"Could not decode {path}")


def scan_file(path: Path, *, approvals: Iterable[Approval] = ()) -> list[Finding]:
    """Read and scan one exported VBA component."""

    return scan_text(path, _read_vba_text(path), approvals=approvals)


def scan_tree(
    root: Path, *, approvals: Iterable[Approval] = ()
) -> tuple[list[Finding], int]:
    """Scan every supported VBA source below a directory."""

    paths = sorted(
        (
            path
            for path in root.rglob("*")
            if path.is_file() and path.suffix.lower() in VBA_EXTENSIONS
        ),
        key=lambda path: str(path).casefold(),
    )
    findings: list[Finding] = []
    for path in paths:
        findings.extend(scan_file(path, approvals=approvals))
    return findings, len(paths)


def load_approvals(path: Path | None) -> tuple[Approval, ...]:
    """Load narrow approvals from JSON; an approval must always include a reason."""

    if path is None:
        return ()
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"Could not read approval file {path}: {exc}") from exc

    if not isinstance(payload, dict):
        raise ValueError("Approval file must contain a JSON object.")
    raw_approvals = payload.get("approvals")
    if not isinstance(raw_approvals, list):
        raise ValueError("Approval file must contain an 'approvals' list.")

    return tuple(
        _parse_approval(index, item)
        for index, item in enumerate(raw_approvals, start=1)
    )


def _parse_approval(index: int, item: object) -> Approval:
    if not isinstance(item, dict):
        raise ValueError(f"Approval {index} must be an object.")
    try:
        raw_path = item["path"]
        raw_rule_id = item["rule_id"]
        raw_line_regex = item["line_regex"]
        raw_reason = item["reason"]
    except KeyError as exc:
        raise ValueError(f"Approval {index} is missing {exc.args[0]!r}.") from exc
    if not all(
        isinstance(value, str)
        for value in (raw_path, raw_rule_id, raw_line_regex, raw_reason)
    ):
        raise ValueError(f"Approval {index} fields must all be strings.")
    path_glob = raw_path.replace("\\", "/").strip()
    rule_id = raw_rule_id.strip()
    line_regex = raw_line_regex
    reason = raw_reason.strip()
    if not path_glob or any(character in path_glob for character in "*?[]"):
        raise ValueError(
            f"Approval {index} path must name one exact file without wildcards."
        )
    if path_glob.startswith("/") or re.match(r"^[A-Za-z]:/", path_glob):
        raise ValueError(f"Approval {index} path must be repository-relative.")
    if ".." in Path(path_glob).parts:
        raise ValueError(f"Approval {index} path must not contain '..'.")
    if Path(path_glob).suffix.lower() not in VBA_EXTENSIONS:
        raise ValueError(f"Approval {index} path must name a VBA source file.")
    if rule_id not in {rule.rule_id for rule in RULES}:
        raise ValueError(f"Approval {index} uses unknown rule_id {rule_id!r}.")
    if not reason:
        raise ValueError(f"Approval {index} must include a non-empty reason.")
    try:
        compiled = re.compile(line_regex, re.IGNORECASE)
    except re.error as exc:
        raise ValueError(f"Approval {index} has invalid line_regex: {exc}") from exc
    return Approval(path_glob, rule_id, compiled, reason)


def _summary(findings: Iterable[Finding]) -> dict[str, int]:
    counts = {"error": 0, "warning": 0, "info": 0, "approved": 0}
    for finding in findings:
        if finding.approved:
            counts["approved"] += 1
        else:
            counts[finding.severity] += 1
    return counts


def _fails(findings: Iterable[Finding], fail_on: str) -> bool:
    if fail_on == "never":
        return False
    threshold = SEVERITY_RANK[fail_on]
    return any(
        not finding.approved and SEVERITY_RANK[finding.severity] >= threshold
        for finding in findings
    )


def _print_text(
    findings: Sequence[Finding], scanned_files: int, show_approved: bool
) -> None:
    visible = [finding for finding in findings if show_approved or not finding.approved]
    for finding in visible:
        status = "APPROVED" if finding.approved else finding.severity.upper()
        print(
            f"{status:8} {finding.path}:{finding.line} [{finding.rule_id}] "
            f"{finding.message}\n         {finding.code}"
        )
        if finding.approved:
            print(f"         Reason: {finding.approval_reason}")

    counts = _summary(findings)
    print(
        "\nSummary: "
        f"files={scanned_files}, errors={counts['error']}, "
        f"warnings={counts['warning']}, info={counts['info']}, "
        f"approved={counts['approved']}"
    )


def _print_json(findings: Sequence[Finding], scanned_files: int) -> None:
    print(
        json.dumps(
            {
                "scanned_files": scanned_files,
                "summary": _summary(findings),
                "findings": [asdict(finding) for finding in findings],
            },
            indent=2,
            ensure_ascii=False,
        )
    )


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Scan exported VBA source for security-relevant operations."
    )
    parser.add_argument("root", nargs="?", type=Path, default=Path("vba"))
    parser.add_argument(
        "--fail-on",
        choices=("error", "warning", "info", "never"),
        default="error",
        help="Lowest unapproved severity that returns exit code 1 (default: error)",
    )
    parser.add_argument(
        "--approvals", type=Path, help="JSON file with narrow approvals"
    )
    parser.add_argument("--show-approved", action="store_true")
    parser.add_argument("--format", choices=("text", "json"), default="text")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    if not args.root.is_dir():
        print(
            f"ERROR: VBA source directory does not exist: {args.root}", file=sys.stderr
        )
        return 2
    try:
        approvals = load_approvals(args.approvals)
        findings, scanned_files = scan_tree(args.root, approvals=approvals)
    except (OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if args.format == "json":
        _print_json(findings, scanned_files)
    else:
        _print_text(findings, scanned_files, args.show_approved)
    return 1 if _fails(findings, args.fail_on) else 0


if __name__ == "__main__":
    raise SystemExit(main())
