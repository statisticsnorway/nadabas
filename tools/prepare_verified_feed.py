"""Prepare an update feed only from a clean checkout with an approved SSH commit."""

import argparse
import json
import re
import shutil
import subprocess
from pathlib import Path

from verify_release_source import verify


def check_workbook_release(args, repository):
    if not args.sign_tool or args.sign_tool.name.lower() != "signtool.exe":
        raise ValueError("Supply --sign-tool with the trusted Windows SDK SignTool.")
    args.sign_tool = args.sign_tool.resolve(strict=True)
    module = repository / "vba/modules/InterfaceVersionUpdate.bas"
    version = re.search(
        r'^Private Const CURRENT_VERSION As String = "([0-9.]+)"$',
        module.read_text(encoding="utf-8-sig"),
        re.MULTILINE,
    )
    match = re.fullmatch(r"workbook-(stable|preview)-(\d{1,2}\.\d{2}\.\d{3})", args.tag)
    legacy = args.tag == "workbook-pilot-6.02.018"
    if not version or not (
        (match and match[2] == version[1]) or (legacy and version[1] == "6.02.018")
    ):
        raise ValueError("The release tag must match the committed VBA version.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--allowed-signers", type=Path, required=True)
    parser.add_argument("--feed-key", type=Path, required=True)
    payload = parser.add_mutually_exclusive_group(required=True)
    payload.add_argument("--installer", type=Path)
    payload.add_argument("--workbook", type=Path)
    payload.add_argument(
        "--pilot-workbook", dest="workbook", type=Path, help=argparse.SUPPRESS
    )
    parser.add_argument("--tag", required=True)
    parser.add_argument(
        "--sign-tool",
        type=Path,
        help="Windows SDK SignTool for signed workbook updates",
    )
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument(
        "--excel-package",
        action="store_true",
        help="Prepare the NADABAS for Excel update channel",
    )
    args = parser.parse_args()
    repository = Path(__file__).resolve().parents[1]
    status = subprocess.check_output(
        ["git", "-C", str(repository), "status", "--porcelain"],
        text=True,
    )
    if status.strip():
        raise ValueError(
            "Commit and review the release changes before preparing a feed."
        )
    evidence = verify(repository, "HEAD", args.allowed_signers)
    catalog = args.workbook and args.tag not in {
        "compact-workbook-pilot-02",
        "compact-workbook-pilot-03",
    }
    if catalog:
        check_workbook_release(args, repository)
    output = args.output.resolve()
    if output.exists():
        raise ValueError("Choose a new output directory.")
    subprocess.run(
        [
            "dotnet",
            "run",
            "--project",
            str(repository / "dotnet/tools/Nadabas.FeedSigning"),
            "-c",
            "Release",
            *(["-p:FrameworkPackageUpdater=true"] if args.excel_package else []),
            *(
                ["-p:WorkbookTrial017=true"]
                if args.workbook and args.tag == "compact-workbook-pilot-03"
                else []
            ),
            "--",
            "prepare-workbook" if args.workbook else "prepare-feed",
            str(args.feed_key.resolve(strict=True)),
            str((args.workbook or args.installer).resolve(strict=True)),
            args.tag,
            str(output),
        ],
        check=True,
    )
    if catalog:
        subprocess.run(
            [
                shutil.which("pwsh.exe") or "powershell.exe",
                "-NoProfile",
                "-File",
                str(repository / "tools/sign_workbook_catalog.ps1"),
                "-ReleaseDirectory",
                str(output),
                "-SignTool",
                str(args.sign_tool),
            ],
            check=True,
        )
    (output / "source-verification.json").write_text(
        json.dumps(evidence, indent=2), encoding="utf-8"
    )


if __name__ == "__main__":
    main()
