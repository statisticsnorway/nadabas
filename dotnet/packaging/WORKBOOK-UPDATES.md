# Signed workbook and installer releases

### Workbook releases

A workbook-only update requires three assets on the same GitHub pre-release.
Keep the public **Latest** release unchanged.

| Asset | Purpose |
| --- | --- |
| `NADABAS.xlam` | Excel add-in signed by the approved Office publisher |
| `workbook-v1.txt` | Signed version, byte length, SHA-256 digest and signature over the workbook |
| `workbook-v1.cat` | Timestamped Windows catalog signed by the approved publisher and covering the release record |

Installed clients require the technical tag `workbook-pilot-<version>` and the
existing receipt format. Use **NADABAS** followed by the version as the title.
The updater selects a complete pre-release from the first 50 GitHub results,
checks the signed version against the tag, and enforces the configured policy.
The GitHub listing alone cannot authorize an update.

Use a clean checkout of the SSH-approved source. The workbook builder
`python -m tools.prepare_workbook_update` takes an approved template and a
new output path ending in `NADABAS.xlam`. Review its `--dry-run` output before
saving. The builder compares the VBA source before and after saving and
preserves both ribbon definitions. The repository importer derives the
code-only `NativeUpdate` module name from the filename.

Verify the Office signature and record the uppercase digest of the final file
in `dotnet/releases/workbook-pilot-<version>.sha256` before signing the release
commit. Use `tools/prepare_verified_feed.py --workbook` with the matching tag,
trusted external signers, protected feed key, Windows SDK SignTool and a new
output directory. Keep the signing evidence and private keys outside Git.
Never overwrite a published version. See [signing and recovery](RELEASE-SIGNING.md).

### Setup releases

Use `tools/build_framework_pilot.ps1` from an approved checkout. The supported
workbook identities and package version are pinned in the build script and
`NativeDeployment.cs`. Pass the signed recovery workbook as `-Workbook` and
the signed active workbook as `-BundledWorkbook`. Supply the Inno Setup
compiler, Windows SDK SignTool and a new absolute output directory.

Distribute only the signed executable from the `package` folder. Changes to
the updater, installer or trusted publishers require a reviewed Setup.
[Installation and migration](LOADER-INSTALLER.md) describes the installed files.
[Automatic updates](AUTOMATIC-UPDATES.md) describes scheduling and policy.
