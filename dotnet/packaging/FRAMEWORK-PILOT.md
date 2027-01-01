# Earlier NADABAS Framework installer pilots

For the two-PC workbook update trial, follow the
[compact workbook pilot guide](COMPACT-WORKBOOK-PILOT.md).

For the earlier 6.2.13.1 trial, give participants the signed
`NADABAS-6.2.13.1-Setup.exe` and use test copies of the workbooks and databases.
The Windows product name is **NADABAS for Excel**. The first three installer
version numbers identify the workbook release and the fourth identifies the
packaging revision. Keep the historical internal identifiers in the operator
records below.

New users install under `%LOCALAPPDATA%\NADABAS\Excel`. An existing internal
installation upgrades under its registered directory to preserve its Excel
startup entry, backup and uninstall history. A managed installation retains
its separate update path. The 6.2.13.1 package includes the project license
and the approved, byte-identical workbook and startup components from 1.1.3.

## Workbook password pilot 6.2.14.1

Use the signed `NADABAS-6.2.14.1-Setup.exe`. The workbook identifies itself
as 6.02.014 in **NADABAS > About**. Both startup add-ins verify the
new signed workbook before opening it. Build using the approved 6.02.014
workbook and the default package version. For upgrade acceptance supply the
signed 6.2.13.1 payload as PreviousSignedPayload. The public update check can
still show the last public workbook version.

## Automatic update pilot (earlier full-installer channel)

This procedure describes the 6.2.14.2 to 6.2.15.1 installer trial. Its client
reads GitHub's **Latest** release to locate the signed full-installer appcast.
For an approved stable release using this channel, attach the signed installer,
`appcast.xml`, and `appcast.xml.signature` to the versioned GitHub release
and publish it as **Latest** so the client discovers it.

The earlier trial used local Setup 6.2.14.2, which reports workbook version
6.02.014. The proposed target was `v6.02.015` with
[Setup 6.2.15.1](INSTALL-6.2.15.1.md). The
[compact workbook pilot](COMPACT-WORKBOOK-PILOT.md) uses a dedicated
pre-release and leaves **Latest** on the stable release.

After publication, select **Check for updates**. When the download is ready,
save your work and select **Restart Excel and update NADABAS**. Open **About**
after Excel reopens and check that the workbook reports **6.02.015**.
Automatic checks run in the background and are throttled across sessions.

## Internal pilot history

The Framework pilot packages VBA 6.02.013, including its classification import
fix. One Windows Setup contains the signed workbook and both Excel startup
components. A country office can deliver the same file by download, USB or its
internal software portal. Give pilot users the publisher-signed file from the
`package` output. See the [1.1.3 distribution review](#113-distribution-review)
before selecting a pilot environment or using live data.

## On a pilot PC

1. Save your work and close Excel. Run the signed **NADABAS Framework Setup**
   under the Windows account that uses Excel.
2. Choose English, français, português or Bahasa Indonesia and select **Install**.
3. Start Excel normally. Open **NADABAS → About** and confirm **6.02.013**.
4. In the NADABAS Administration menu, select **Check for updates**. Keep typing
   in a workbook while the check runs. The result shows the installed and
   published workbook versions. The Setup version for this pilot is **1.1.3**.

Setup targets Windows desktop Excel 2016 and later using the Office 16 registry
family, with x86 or x64 Excel and .NET Framework 4.8 or later. It checks the
registered Excel executable. If Framework is missing, ask local IT to provision
it once according to the organization's policy. Many Windows installations
already include it. The core pilot needs no .NET 10 installation or runtime ZIPs.
The setup UI is in English. The language choice applies inside NADABAS.
[Excel-DNA installation](https://excel-dna.net/docs/guides-basic/installing-your-add-in/)
and [Microsoft's Framework deployment guide](https://learn.microsoft.com/en-us/dotnet/framework/deployment/deployment-guide-for-developers).

**Existing VBA installations.** With Setup **1.1.3**, close Excel and run Setup
whether the old add-in is enabled or disabled. When a single startup entry
points to `%APPDATA%\Microsoft\AddIns\NADABAS.xlam` on a local drive, Setup
backs up the entry and file and switches that entry to the pilot. This also
works for older or locally customized copies. An inactive add-in stays in its
original location and remains inactive. The pilot loads the signed 6.02.013
workbook included in Setup. If Setup 1.1.0 stopped at “cannot migrate this
NADABAS file automatically”, cancel it and use the signed 1.1.3 installer.

If two entries or folders claim the active add-in, give support the entry
and path displayed by Setup. Existing managed-updater installations have
a separate update path. Use a separate Windows profile to pilot them alongside
the Framework installer.

**Repair and return to VBA.** Close Excel and rerun the same signed Setup from
any folder. To leave the pilot, close Excel and uninstall **NADABAS Framework
Pilot** in Windows Installed apps. For a migrated user, uninstall restores the
saved VBA registration and original workbook. A fresh installation removes
its own startup entry. A previously inactive add-in stays inactive. For a
locally customized version, restore the original file from the backup if it
was removed after installation. A changed workbook or conflicting entry
requires review. Each completed migration retains its backup beside the
installation. A fresh installation archives a verified backup from a previous
uninstall before recording the current state. Workbooks and databases stay in
their original locations.

## Pilot acceptance

Use a disposable database, a representative workbook copy and a standard
Windows account under the country's normal Office policy. Record Windows and
Excel builds, Excel bitness, installed Framework, database provider and result.

| Environment | Acceptance evidence to collect |
| --- | --- |
| Excel 2016 x86 on x64 Windows, no .NET 10, offline | First install, one ribbon after ordinary restart, About, load/save and reopen |
| Current x64 desktop Excel with existing 6.02.012 | Language retained, upgrade, repair from a second folder, uninstall and ordinary VBA startup |
| Restricted Office installation | Publisher trusted through the organization's process, or an actionable policy refusal for IT |

Test the selected database backend with a driver matching Excel. Test a
second Excel window and an unsaved workbook before closing Excel for repair.
These rows are acceptance targets. The automated rehearsal exercises the
actual installers using dedicated per-user test keys and copied files.

## Build and validate

From the repository root, supply the actual input paths in PowerShell 7.
`$output` must be a new absolute directory. For 6.2.13.1, use the archived
1.1.3 signed payload directory as the source of the workbook and both XLLs.
The builder checks all three hashes and SSB signatures, then creates ordinary
and isolated Setup variants. Use `-Pilot113Payload` if the signed XLLs are in
a different directory from the signed workbook.

```powershell
./tools/build_framework_pilot.ps1 -Workbook $signedWorkbook -Compiler $iscc -Output $output
./tools/test_framework_pilot.ps1 -BuildDirectory $output -LegacyWorkbook $signed602012 -CheckInstalledExcel
```

For a 1.1.3 upgrade rehearsal, add `-PreviousSignedPayload` with the archived
1.1.2 payload directory. The rehearsal tests both Excel architectures, checks
that modified files are preserved, and retries after an unsuccessful backup.
An optional `-SimulateExcelState` also tests refusal when Excel is open using
the isolated installer. The ordinary installer always checks the real process state.

For a signed 6.2.13.1 build, run the builder from a clean SSH-approved checkout
with a fresh output and `-SignTool $signtool` on the signing workstation. It
uses the repository's configured external allowed-signers file or an explicit
`-AllowedSigners` path. The build record identifies the verified source commit,
compiler version and signed inputs. For the installer-only 1.1.1 update, pass
`-PackageVersion 1.1.1 -Pilot110Payload` pointing to the 1.1.0 signed payload directory so installed
XLLs retain the same identity on repair. The builder verifies both pinned
hashes and timestamped publisher signatures. The operator enters any token
PIN in the local provider dialog. The builder timestamps and verifies Setup.
Inno also signs the uninstaller. The unsigned ordinary variant refuses installation.
The `smoke` output targets a synthetic Excel registration and a fixed test folder.

## GitHub updates

In 1.1.2 the signed Framework XLL takes over the workbook's update command.
It reads the latest public GitHub release on a worker thread. Both `V.6.02.013`
and `v6.02.013` identify workbook 6.02.013. A manual check shows progress
in a modeless window and reports a server status, connection error, or invalid
release response separately. The automatic check shares the VBA preference and
weekly attempt date. A published newer workbook offers the NADABAS download page.
Version 1.1.3 starts considering automatic checks one minute after initialization.
Only a due check contacts GitHub, at most once per week in ordinary use. A
manual check can run immediately. In legacy CLR hosts that only offer protocols
older than TLS 1.2, the checker requests TLS 1.2 for its own connection.
Modern hosts keep their defaults. Diagnostic codes distinguish TLS negotiation,
certificate trust, DNS, proxy resolution, and HTTP responses.
An existing signed 1.1.0, 1.1.1 or 1.1.2 pilot upgrades in place with Excel closed.
Setup verifies the previous workbook and architecture-specific XLL before replacement.
Use the same official 1.1.3 package for repair. Automatic package
download, publisher verification and restart are implemented in the modern
loader. Moving those functions to the compact pilot requires an update helper
that can run on its target PCs, a compatible package identity and a tested
handoff. Publish the managed appcast only after a signed end-to-end pilot. See
[automatic updates and IT policy](AUTOMATIC-UPDATES.md).

## 1.1.3 distribution review

Reviewed on 2026-12-10. Keep this build in supervised pilots using disposable
workbooks and databases. The maintainer confirmed fast startup and a manual
**Check for updates** result of **6.02.013** in ordinary Excel on one PC.

| Finding | What must be demonstrated before wider use |
| --- | --- |
| **A cancelled database save can finish with “Workbook is saved”.** In the signed VBA, a conflict in a later data area sets `CancelSave`. The area loop stops. `PutDataFromRange` returns to `DoSaveData`, which shows the normal summary and can clear both the workbook and database dirty flags when `SaveAfterSave` is on. Earlier areas can already have been written. | Propagate completed, cancelled and partially saved outcomes to the interactive, combined load/save and batch callers. On database copies, decline a conflict in the second of two areas. Check the rows actually written, both dirty indicators, the user message and the result of a retry. Exercise each database backend intended for distribution. |
| **One missing installed file blocks both repair and uninstall.** Both entry points in `framework-pilot.iss` call `VerifyPayload` before proceeding. An isolated install using the signed payload reproduced this with a missing `NADABAS.xlam`. Repair exited with code 7 and left it missing. Uninstall exited with code 1. Restoring the original test file allowed uninstall to finish. | Recover a missing owned XLAM or XLL from the same signed installer and allow safe removal. Preserve existing files of unknown identity, the original VBA backup and unrelated Excel registrations. Test fresh and migrated installs. |
| **SQL password authentication stores the password as clear text.** `SaveDBSettings` in `InterfaceRegistry.bas` writes the value to the current user's registry. This affects sites that enter a SQL username and password. | Use Windows-integrated authentication for SQL pilots where available. Before enabling SQL password authentication more widely, remove persistent clear-text storage, handle previously saved credentials, and verify the behaviour with a disposable account. |
| **The package record identifies the binaries but does not identify an approved source commit.** At the reviewed checkout (`0bc657b`), the Framework-specific loader, Inno entry point and builder were present as local untracked files. The Windows CI build of `Nadabas.ExcelStartup` omits `FrameworkVbaPrototype=true`. | Build both pilot XLLs and Setup from a clean, SSH-approved revision. Record the source commit, tool versions, input and output hashes, and installer rehearsal together. Include the project's [license notice](../../LICENSE.md) in the distribution. The current Setup file list omits a standalone notice. |
| **The update command reports workbook versions only.** Setup 1.1.2 and 1.1.3 both report VBA 6.02.013. The compact client offers a download page when a newer workbook exists. Its automatic check reads the VBA user preference. The machine-level package policy is implemented in the separate managed updater. | For a manually distributed pilot, name the person or IT service responsible for installing Setup fixes. Before promising automatic delivery, demonstrate an upgrade that changes only the loader, applies the intended IT policy, verifies the package and recovers after an interrupted update. |

### Evidence and remaining acceptance

- Windows signature verification succeeded for Setup, both XLLs and the XLAM.
  All four SHA-256 values matched the archived `package-record.json`. Setup
  SHA-256 was `1E6A771BA757304FAB50586B8DD9431AFBEFA65F2019763DD53ADD2D212BE69F`.
- The review reran 240 .NET tests and 143 Python tests successfully. One
  Python test was skipped. The existing 1.1.3 rehearsal records 37 passing
  isolated installer checks. The missing-file case above was a separate run
  with synthetic registration. It left the ordinary Excel installation alone.
- The repository's static VBA rules scanned all 191 components extracted
  from the signed XLAM with the 6.02.013 approvals. They reported 14 warnings,
  24 informational matches, two approved matches and zero error-level matches.
  The save and credential procedures were also checked against the signed file.
  The database findings describe code paths. Runtime database acceptance on
  copies is still due.
- Run the [pilot acceptance matrix](#pilot-acceptance) on an ordinary Excel
  2016 x86 installation and a representative x64 installation under the local
  Office policy. Include a standard account, first startup offline, and
  open/load/save/reopen using the country's database provider. The signed VBA
  project references ADO, ADOX and Jet and Replication Objects among other
  libraries. Verify the actual workflows on the target machine. Include two
  users working against the same disposable database for the conflict test.
