# Native Excel add-in pilot 6.2.14.6

Excel opens the signed `AddIn\NADABAS.xlam` directly through one per-user
Office 16.0 OPEN entry. The pilot installs no XLL and leaves Excel's trust
settings unchanged. The same workbook serves x86 and x64 Excel. The
out-of-process updater uses .NET Framework 4.8. Setup uses Inno Setup for
installation and removal and calls the .NET application to prepare the
verified active file.

## Local changes awaiting a new signed pilot

The signed 6.02.014 and 6.02.015 workbooks and Setup 6.2.14.6 remain
unchanged. Their public release check can report a network error on a
successful response containing a tag such as `V.6.02.013`. Do not use that
ribbon check to test the prerelease in these builds.

For the next workbook include both `InterfaceVersionUpdate.bas` and
`NativeUpdate.bas` and update the Office UI resources. The direct Excel
installation skips the legacy weekly request. A manual ribbon click checks
the publisher of the installed helper, then starts the same `check` command
as the Start menu shortcut. A failed handoff must never switch to the public
feed. An unmanaged workbook still checks the public Latest tag and accepts
both `V.` and `v` prefixes. The existing XLL command remains available to
older managed sessions.

The new helper asks before retrying a previously failed activation. A
declined retry, a failed verification or a restore must preserve the block.
Only an explicit retry of that exact release can replace the block with a
verified pending update. Automatic checks do not retry it.

Before signing, assign fresh workbook and Setup versions and approve the
new signed files. The existing pilot feed is pinned to 6.02.015. Do not
replace its assets or distribute a rebuilt 6.2.14.6. Run
`python tools/test_native_update_windows.py <signed-helper> <unsigned-helper>`
in a test profile with existing VBA project access. This uses an unsaved
workbook and records the launch decision without running the helper. Test
the actual ribbon command and restart separately in x86 and x64 Excel.

## Pilot checklist

1. Save work and close Excel. Run the signed Setup as the normal Windows
   user. Supported starting points are a clean installation, the standard
   per-user VBA registration, and the signed 6.2.14.4 and 6.2.14.5 pilots.
   Leave automatic checks selected to check after installation and at
   Windows sign-in. The shortcut is in the user's Startup folder. No service
   or scheduled task is required.
2. Start Excel, choose Blank workbook and select a cell. Compare against the
   previous VBA installation on the same PC. Confirm the full NADABAS tab
   and About version. Check a copy of a NADABAS workbook with DBLinks.
   Verify the active file is in the AddIn folder. An old XLL may still
   exist in an upgraded folder but must not be registered for startup.
3. A clean installation starts with 6.02.014. The existing prerelease
   supplies 6.02.015. An already active 6.02.015 is preserved. A check
   can finish before the first Excel launch. For a manual pilot check use
   **Start > NADABAS > Check for updates**. The ribbon in these two signed
   workbooks still checks the public Latest release. Its legacy weekly
   reminder shares the date of the last updater attempt and can still run
   after seven days without a check.
4. A verified update can be applied immediately while Excel is closed.
   If Excel is open, save and close all sessions normally. The helper waits
   up to 12 hours for exit. A pending update can be retried at the next
   check. Reopen Excel and verify About. No process is forced to quit.
5. To recover, close Excel and choose **Start > NADABAS > Restore NADABAS**.
   This returns to the approved 6.02.014 baseline and pauses pilot updates.
   Uninstall through Windows to restore the original VBA registration if
   Setup migrated it. The previous cache and migration journal are retained.

## Trust and limitations

The signed Setup pins the baseline, updater and dependencies. The updater
uses the same restricted transport, signed receipt and workbook, IT version
policy, six-hour automatic check interval and signed pilot identity as the
compact pilot. It verifies the selected workbook before writing a temporary
copy next to the active file, checks Excel again, and replaces the file.
A failed state commit restores the previous file. The updater checks Office
publisher trust when a provider is registered. Without a provider the signed
helper accepts only the two exact files verified on the release workstation.
An invalid Office signature never causes fallback to the provider-free path.

Excel enforces Office policy on each open. Direct registration removes the
previous in-process per-open digest check and the XLL's signal after Auto_Open.
An Excel-specific startup failure requires manual Restore. A successful file
replacement cannot prove that the workbook opened. This pilot is limited to
the existing signed 6.02.015 release. A future version needs a new approval.
The pilot does not change macro policies, trusted locations or user databases.

## Local release and rehearsal

Use the approved source and signing procedure in [Release signing](RELEASE-SIGNING.md).
Run `tools/build_framework_pilot.ps1` with `-PackageVersion 6.2.14.6`, the
approved 6.02.014 workbook, the 6.02.015 release directory, Inno compiler and
a new absolute output path. Supply the approved signing tool for a release
build. The ordinary unsigned installer refuses installation.

Run `tools/test_native_pilot.ps1` with `-BuildDirectory`,
`-WorkbookReleaseDirectory` and `-PreviousSignedPayload` (6.2.14.5).
The smoke installer uses a dedicated test registry subtree and an isolated
profile. Its tests do not create live shortcuts or start an automatic check.
The probe uses signed assets and a local HTTP fixture. Real desktop,
performance, network and Windows sign-in acceptance are separate.
