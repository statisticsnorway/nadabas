# Two-PC workbook update and recovery pilot

## Install and update

Ask the pilot coordinator for the signed **NADABAS-6.2.14.4-Setup.exe**
(4.64 MB). One package selects the startup component for 32-bit or 64-bit
Excel. Setup requires .NET Framework 4.8. If it is missing, Setup offers
Microsoft's download page and checks again when you select **Next**. Local IT
can provide .NET Framework 4.8 offline.

1. Save your work, close Excel, and run the signed Setup using your usual
   Windows account. Open Excel and verify **6.02.014** in **NADABAS > About**.
2. Wait for the automatic update notification or select **Check for updates**.
   Excel downloads the signed update from the
   [6.02.015 pre-release](https://github.com/statisticsnorway/nadabas/releases/tag/compact-workbook-pilot-02).
   Obtain Setup from the coordinator. Excel fetches the two pre-release files itself.
3. When the update is ready, save your work and close any other Excel sessions.
   Select **Restart Excel and update NADABAS**.
4. When Excel reopens, confirm **6.02.015** in **NADABAS > About**.

## Restore 6.02.014

1. Save your work and close every Excel window.
2. Choose **Restore NADABAS** from the Windows Start menu.
3. Reopen Excel and verify **6.02.014** in **NADABAS > About**.

Restore works offline and pauses pilot updates. Workbooks and databases are
outside the installation and update folders.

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
   **workbook-v1.txt** to the dedicated **compact-workbook-pilot-02** pre-release.
   The signed 284-byte record identifies the version, length, and SHA-256 of
   the 1,953,765-byte add-in. The updater verifies the Ed25519 signatures and
   the add-in's Office publisher before staging it. Leave **Latest** and the
   stable appcast on the stable release. Keep an offline copy of the previous
   signed installer.

## Verify on both pilot PCs

The pre-release and its two files are published. Desktop acceptance on both
PCs is pending until the maintainer records the results.

Choose a clean profile or an eligible signed 6.02.013 or 6.02.014 installation.
Use a fresh profile on a PC already on 6.02.015. Aim for one PC with 32-bit
Excel and one with 64-bit Excel. Record the Excel version, bitness, Framework
prerequisite status, and outcomes separately for each PC.

| Scenario | Expected result |
| --- | --- |
| Both PCs, initial setup and startup | With Excel offline after installation, **About** shows **6.02.014**. The test workbook opens. |
| PC 1, online update and restart | **Check for updates** or the automatic check offers **6.02.015**. Unsaved work or another Excel process delays restart. After saving and closing other sessions, Excel restarts and **About** shows **6.02.015**. |
| PC 2, restart after disconnecting | Stage the update while online, then disconnect before restarting. Excel opens offline and **About** shows **6.02.015**. |
| Both PCs, load and save | After updating, use a test workbook and test database copy. Load a known value, save a test change, then reload it to confirm it was written. |
| Both PCs, recovery | Run **Restore NADABAS** after closing Excel. **About** shows **6.02.014**, the test workbook and database are still usable, and pilot updates remain paused. |

A normal close and reopen also tries a staged update. Automatic checks begin
after one minute and are throttled across sessions for six hours. Once updated,
a repeat check should fetch only the release record.

## Troubleshoot update and recovery

* An interrupted download, invalid signature or unapproved publisher leaves
  the working version active. Retry **Check for updates** after the cause
  has been resolved.
* Before trying a new workbook, the loader records a trial. Excel must open
  the verified file, report the expected version and return from VBA startup.
  If Excel exits before confirmation, reopen Excel to use the previous working
  version. The failed version is then blocked from restaging.
* If Excel disables the XLL after a crash, IT may also need to re-enable the
  signed NADABAS startup component under Disabled Items. If the baseline or
  installer needs replacement, stop testing, uninstall with Excel closed and
  run the previously accepted signed Setup. Uninstall retains the update cache
  beside the installation and the legacy migration backup. A fresh pilot
  installation opts back in after manual recovery.

This fixed prerelease endpoint exercises one signed workbook release. Record
actual GitHub delivery, Excel restart and recovery on both desktops before
selecting a production update channel.
