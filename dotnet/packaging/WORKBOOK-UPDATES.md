# Signed workbook and installer releases

### Workbook releases

A workbook-only update requires three assets on the same GitHub release.
Keep the public **Latest** release unchanged.

| Asset | Purpose |
| --- | --- |
| `NADABAS.xlam` | Excel add-in signed by the approved Office publisher |
| `workbook-v1.txt` | Signed channel, version, byte length, SHA-256 digest and signature over the workbook |
| `workbook-v1.cat` | Timestamped Windows catalog signed by the approved publisher and covering the release record |

Setup 6.2.19.2 and later use two channels. Each release needs its own new
version number, even if the only change is promotion from preview to stable.

| Audience | Exact tag | GitHub publication |
| --- | --- | --- |
| All users | `workbook-stable-<version>` | Regular release with **Set as the latest release** off |
| Opted-in testers | `workbook-preview-<version>` | Pre-release |

Setup 6.2.19.1 and earlier cannot follow these tags. Upgrade those clients
with the signed installer once. Retire the previous `workbook-pilot-` tags
without changing or deleting existing assets.

The updater selects the highest eligible version among the first 50 public
GitHub releases. Preview participants also receive newer stable versions.
The release tag, pre-release flag and signed channel must agree. A signed
receipt cannot move between channels. Keep all three asset names unchanged.
A channel change never downgrades an installed version.

Use a clean checkout of the SSH-approved source. The workbook builder
`python -m tools.prepare_workbook_update` takes an approved template and a
new output path ending in `NADABAS.xlam`. Review its `--dry-run` output before
saving. The builder compares the VBA source before and after saving and
preserves both ribbon definitions. The repository importer derives the
code-only `NativeUpdate` module name from the filename.

Verify the Office signature and record the uppercase digest of the final file
in `dotnet/releases/<exact-tag>.sha256` before signing the release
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
