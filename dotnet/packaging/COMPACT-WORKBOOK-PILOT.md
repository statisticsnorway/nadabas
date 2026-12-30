# Two-PC workbook update and recovery pilot

For the separate pilot with direct Excel registration and an out-of-process
updater, see [Native Excel add-in pilot](NATIVE-EXCEL-PILOT.md).

## Install and update

Ask the pilot coordinator for the signed Setup assigned to your PC.
The original pilot uses 6.2.14.4. The 6.2.14.5 repair targets PCs where
Windows cannot check Office signatures. Use it only after the coordinator
has supplied the signed build. One package selects the startup component for 32-bit or 64-bit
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
   Select **Restart Excel and update NADABAS** or close all Excel windows
   normally and open Excel again. The second option also works when Office
   cannot launch the restart helper, provided the update is already staged.
4. When Excel reopens, confirm **6.02.015** in **NADABAS > About**.

## Restore 6.02.014

1. Save your work and close every Excel window.
2. Choose **Restore NADABAS** from the Windows Start menu.
3. Reopen Excel and verify **6.02.014** in **NADABAS > About**.

Restore works offline and pauses pilot updates. Workbooks and databases are
outside the installation and update folders.

## Verify the repair on an affected PC

1. Record the installed version and whether the original helper verifies
   its own Windows signature and the published 6.02.015 workbook. A successful
   Windows check with an unsuccessful Office check helps isolate the provider.
   Keep the PC's existing Office and Windows security settings.
2. Close Excel and install the signed 6.2.14.5 repair over 6.2.14.4 as the
   same Windows user. If the uninstall entry is missing, Setup checks for the
   original Excel startup entry, installation log and exact 6.2.14.4 files
   in the standard installation folder before repairing it.
3. On a PC still running 6.02.014, select **Check for updates** to bypass
   the previous check interval. Wait for the signed update, restart Excel,
   verify 6.02.015 and follow **Restore 6.02.014** above. Record the exact
   message if a check fails. An existing cache may already contain an
   approved update.

## Prepare the 6.2.14.5 repair

Use the existing 6.02.014 baseline and a local copy of both published
6.02.015 assets. On the release workstation, build with
`tools/build_framework_pilot.ps1 -PackageVersion 6.2.14.5 -WorkbookReleaseDirectory <assets>`
and the usual workbook, compiler, fresh output directory and signing arguments.
The build checks the Office publisher, the two Ed25519 signatures, the version
and the approved workbook digest before signing. Reuse the published pilot tag.

The repair accepts only the approved 6.02.015 update, including during cache
activation. Where an Office signature provider is available, Windows verifies
the Office publisher. A 32-bit client can also use the native Windows verifier.
When neither applicable registry view has the Office Open XML provider,
the loader verifies the helper's pinned SHA-256 and SSB Authenticode signature.
The release build checks that the helper recognizes the approved workbook
before pinning the helper. The loader checks the exact workbook bytes against
the same compiled approval in process. This path reads the signed helper
without launching it. A failed Office signature verification never triggers
this alternative.
Excel's macro policy still applies. Both the release record and the workbook
must pass Ed25519 verification. The Office publisher check for a PC without
the provider takes place on the release workstation before signing the repair.
This approval covers one pilot release. A future update needs its own approval.

Run `tools/test_framework_pilot.ps1` with `-PreviousSignedPayload` pointing
to the original signed 6.2.14.4 payload. Run `tools/test_compact_workbook.ps1`
against the signed repair to exercise the approval path in both process
architectures. An unsigned build must fail the Windows publisher check on
this path. Repeat the desktop steps on a PC without the Office provider.

## Deployment differences to test before general release

Keep one signed set of release files and the same verification requirements
across deployment methods. A country may require IT to control which version
is available. Never change machine policy, trust a publisher on the user's
behalf, add a trusted directory or remove internet markings to make a check
pass. Excel can still block [downloaded add-ins](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked).

| Environment | Pilot acceptance test |
| --- | --- |
| Standard user, Office SIP absent | Verify both workbook signatures on the release PC. On the desktop, check automatic staging, normal close and reopen, version confirmation and recovery with 32-bit and 64-bit Excel. |
| Office SIP present | Check the publisher through the appropriate Windows provider. Reject an invalid signature. With 32-bit Excel the native Windows retry can require a child process. |
| Office cannot start child processes | With no applicable SIP, verify staging without starting the helper. Close Excel normally. Test the message when automatic restart is unavailable. Keep [Defender rules](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-reference) in force. |
| GitHub, proxy or certificate service unavailable | Retain the working version. Record which check failed. Test offline restart after successful staging separately from first-time verification without a network. |
| Managed or offline deployment | Check the [update policy](AUTOMATIC-UPDATES.md#it-policy-and-user-preference), including disabled downloads and a version pin. Today IT can distribute an approved signed Setup. Import of workbook-only releases from IT media is proposed work. |

### Candidate for future releases

Move the per-version approval out of the installer. Evaluate a timestamped,
SSB-signed [Windows catalog](https://learn.microsoft.com/en-us/windows-hardware/drivers/install/catalog-files)
covering the exact signed release record. The record already binds the workbook
version, size, SHA-256 and Ed25519 signature. Check the VBA publisher with
[Office SIP](https://www.microsoft.com/en-us/download/details.aspx?id=56617)
on the release workstation before approving the record. On the client verify
both the pinned catalog signer and [membership of the actual record](https://learn.microsoft.com/en-us/windows/win32/api/wintrust/ns-wintrust-wintrust_catalog_info).
Check the release record and workbook signatures independently. A catalog hash
match alone proves no publisher identity.

Use the same verifier for GitHub and a future IT-supplied copy. Test a signed
catalog on restricted clients, including unavailable revocation services, key
rotation, mismatched releases and replay of an older release. Define freshness
and rollback rules using [TUF guidance](https://theupdateframework.io/docs/metadata/).
Prove two consecutive workbook updates on the same installation before making
this the distribution format. The current pilot uses only the two existing
assets and its fixed approval.

## Prepare the original 6.2.14.4 pilot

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
