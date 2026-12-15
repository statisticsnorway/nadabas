# Two-PC workbook update and recovery pilot

Setup 6.2.14.4 installs the signed 6.02.014 workbook, the startup component for
the installed Excel architecture and a small restart helper. The managed code
uses .NET Framework 4.8. If it is missing, interactive Setup offers Microsoft's
download page and checks again on Next. IT can provision it offline.

## Prepare locally

1. Build from the reviewed SSH-signed commit with
   `tools/build_framework_pilot.ps1 -PackageVersion 6.2.14.4`, the approved
   6.02.014 workbook, Inno compiler, new output directory and Windows SignTool.
   Verify Setup has a timestamped SSB signature.
2. Run `tools/prepare_verified_feed.py --pilot-workbook <signed-6.02.015.xlam>
   --tag compact-workbook-pilot-02 --allowed-signers <approved-file>
   --feed-key <protected-key-file> --output <new-folder>`. The tool binds the
   version to the approved workbook digest. Verify the result with
   `dotnet run --project dotnet/tools/Nadabas.FeedSigning -c Release --
   verify-workbook <folder>`.
   Run `tools/test_compact_workbook.ps1 -BuildDirectory <build> -ReleaseDirectory
   <folder> -Output <new-fixture>` from the ordinary Windows profile. It uses
   the actual Framework loader and Windows signature providers under both
   process architectures, without opening Excel.
3. Give Setup to the two testers. The maintainer attaches **NADABAS.xlam** and
   **workbook-v1.txt** to the dedicated **compact-workbook-pilot-02** prerelease.
   The record contains the version, length, SHA-256 and Ed25519 signatures for
   metadata and workbook. Leave Latest and the stable appcast on their
   established release. Keep an offline copy of the previous signed installer.

## Run on both PCs

Choose a clean profile or an eligible signed 6.02.013 or 6.02.014 installation.
Use a separate fresh profile on a PC already on 6.02.015. Prefer one x86 and
one x64 Excel. Record Excel version, bitness, Framework prerequisite status
and the results separately for each PC. Use workbook and database copies.

1. Close Excel and install. Open Excel offline and confirm **6.02.014** under
   **NADABAS > About**. Open a test workbook.
2. Connect and select **Check for updates**. Expect **6.02.015**. Unsaved
   work or a second Excel process should delay restart. Save your work, close
   other sessions and select **Restart Excel and update NADABAS**. A normal
   close and reopen also tries a staged update.
3. Confirm **6.02.015**, reopen the same workbook and test load/save on the
   database copy. The update is 1,953,765 workbook bytes plus the release
   record. A repeat check should only fetch the record. Automatic checks
   start after one minute and are throttled across sessions for six hours.
4. On the second PC, stage the update, disconnect and restart. Verify the same
   version offline. Exercise manual recovery on at least one PC.

## Recover

* An interrupted download, invalid signature or unapproved publisher leaves
  the working version active. Retry **Check for updates** after the cause
  has been resolved.
* Before trying a new workbook, the loader records a trial. Excel must open
  the verified file, report the expected version and return from VBA startup.
  If Excel exits before confirmation, reopen Excel to use the previous working
  version. The failed version is then blocked from restaging.
* For a problem discovered later, **save your work, close every Excel window,
  choose Restore NADABAS in the Windows Start menu and reopen Excel**. Check
  **NADABAS > About** for **6.02.014**. Recovery works offline and pauses
  pilot updates. Workbooks and databases are outside the install/update paths.
* If Excel disables the XLL after a crash, IT may also need to re-enable the
  signed NADABAS startup component under Disabled Items. If the baseline or
  installer needs replacement, stop testing, uninstall with Excel closed and
  run the previously accepted signed Setup. Uninstall retains the update cache
  beside the installation and the legacy migration backup. A fresh pilot
  installation opts back in after manual recovery.

This fixed prerelease endpoint exercises one signed workbook release. Record
actual GitHub delivery, Excel restart and recovery on both desktops before
selecting a production update channel.
