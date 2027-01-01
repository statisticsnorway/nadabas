# NADABAS workbook updates

Excel opens the signed `AddIn\NADABAS.xlam` directly through one per-user
Office 16.0 OPEN entry. Setup 6.2.16.3 installs no XLL and leaves Excel's trust
settings unchanged. The same workbook serves x86 and x64 Excel. The
out-of-process updater uses .NET Framework 4.8. Setup uses Inno Setup for
installation and removal and calls the .NET application to prepare the
verified active file.

## VBA 6.02.016 and the update button

The signed 6.02.014 and 6.02.015 workbooks and Setup 6.2.14.6 remain
unchanged. Their public release check can report a network error on a
successful response containing a tag such as `V.6.02.013`. Do not use that
ribbon check to test the prerelease in these builds.

The signed 6.02.016 workbook includes the native button. The direct Excel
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

The first supported prerelease is 6.02.017 on `compact-workbook-pilot-03`.
Newer workbook releases use [signed release catalogs](#publishing-workbook-updates).
Setup 6.2.16.1 still checks the older 6.02.015 release. Upgrade Setup once
to use the integrated offer. The older supervised trial is unnecessary.
Run
`python tools/test_native_update_windows.py <signed-helper> <unsigned-helper>`
in a test profile with existing VBA project access. This uses an unsaved
workbook and records the launch decision without running the helper. Test
the actual ribbon command and restart separately in x86 and x64 Excel.

## Release acceptance

1. Save work and close Excel. Run the signed Setup as the normal Windows
   user. Supported starting points are a clean installation, the standard
   per-user VBA registration, and the signed 6.2.14.4, 6.2.14.5, 6.2.14.6
   and 6.2.16.1 installations. Setup preserves a verified 6.02.017 from the supervised
   trial. Use a PC on 6.02.017 for the 6.02.018 update offer.
2. An automatic check runs after interactive installation and at Windows
   sign-in, subject to IT policy and user preferences. Silent installation
   waits until sign-in. No setup checkbox, service or PowerShell step is
   needed. Reopening Excel alone does not start a network check.
3. On one PC select **OK** when 6.02.018 is ready. If Excel is open, save
   your work and close all Excel windows normally. Wait for installation
   confirmation. The updater never closes Excel and stops waiting after
   12 hours. If interrupted, choose **Start > NADABAS > Check for updates**.
4. On another PC select **Skip update**. Verify **NADABAS > About** still
   shows 6.02.017 and a subsequent sign-in does not offer 6.02.018 again.
   Use **Administration > Check for updates** to request the skipped version.
   Closing the prompt without choosing either button only dismisses this offer.
   Select **OK** on a manual check and repeat the restart step.
5. Start Excel, choose Blank workbook and select a cell. Compare against the
   previous VBA installation on the same PC. Confirm the full NADABAS tab
   and About version. Check a copy of a NADABAS workbook with DBLinks.
   Verify the active file is in the AddIn folder. An old XLL may still
   exist in an upgraded folder but must not be registered for startup.
6. Verify **NADABAS > About** shows **6.02.018**. A manual check should now
   report that NADABAS is up to date. Automatic checks stay silent.
7. To recover, close Excel and choose **Start > NADABAS > Restore NADABAS**.
   Recovery pauses updates. From 6.02.018 expect 6.02.017 if its verified slot exists.
   Restore prefers the previous verified download when
   available. The bundled 6.02.016 is the fallback. Restoring from 6.02.016
   returns to the original 6.02.014 recovery copy.
   Uninstall through Windows to restore the original VBA registration if
   Setup migrated it. The previous cache and migration journal are retained.

## Trust and limitations

The signed Setup pins the baseline, updater and dependencies. The updater
uses the same restricted transport, signed receipt and workbook, IT version
policy and six-hour limit on automatic requests. This interval limits checks
at sign-in. It does not schedule a service. A single helper owns the offer
until the decision and any wait complete. For a skipped or active release
only the list is fetched on the next due check.
The helper verifies the offered workbook before prompting and again before writing a temporary
copy next to the active file, checks Excel again, and replaces the file.
A failed state commit restores the previous file. The updater checks Office
publisher trust when a provider is registered. Without a provider the signed
helper requires the exact pinned legacy bytes or the signed catalog of the
release receipt, in addition to both Ed25519 signatures on downloads.
An invalid Office signature never causes fallback to the provider-free path.

Excel enforces Office policy on each open. Direct registration removes the
previous in-process per-open digest check and the XLL's signal after Auto_Open.
An Excel-specific startup failure requires manual Restore. A successful file
replacement cannot prove that the workbook opened. A future VBA-only version
requires release approval but no new installer. Changes to the updater,
signing trust or installation format still require a reviewed Setup.
Setup does not change macro policies, trusted locations or user databases.

## Publishing workbook updates

Setup 6.2.16.3 requires the exact technical tag prefix below, the existing signed receipt format and GitHub pre-release status. Use **NADABAS 6.02.018** as the public title. Changing the tag prefix or receipt format requires a compatible updater first. Keep the public stable release unchanged.

These steps are for maintainers. Users only need the two buttons in
the update prompt. The existing 6.02.017 release keeps its two original assets.

1. For `6.02.018` use the exact tag `workbook-pilot-6.02.018`.
   From a clean checkout of the signed VBA source run
   `python -m tools.prepare_workbook_update <approved-017> <new-folder>/NADABAS.xlam --dry-run`.
   This release changes only the version and About date. Run again without
   `--dry-run` to save and sign a new copy in Excel.
   Verify the exported VBA source, the version
   in About, both Excel architectures and the Office publisher of the final
   signed XLAM. Record its uppercase SHA-256 as the only line in
   `dotnet/releases/workbook-pilot-6.02.018.sha256`. Include the approval
   and matching VBA source in the reviewed SSH-signed release commit.
2. In a clean checkout follow [release signing](RELEASE-SIGNING.md).
   Run `python tools/prepare_verified_feed.py --workbook <absolute-xlam> --tag workbook-pilot-6.02.018 --allowed-signers <external-allowed-signers> --feed-key <protected-key> --sign-tool <Windows-SDK-signtool.exe> --output <new-directory>`.
   The operator tool checks source approval, the approved digest and the
   Office signer, signs the release record and workbook bytes, then signs
   a SHA-256 Windows catalog covering that exact record. A failed command
   leaves incomplete output. Do not publish it. Keep source verification
   evidence local.
3. Review the three files `NADABAS.xlam`, `workbook-v1.txt` and
   `workbook-v1.cat` and attach them to the same draft. The maintainer
   publishes it as a pre-release and leaves Latest unchanged. Keep earlier
   releases immutable. Do not include Setup, the helper or signing material.
4. Test sign-in and manual discovery on machines with and without the
   Office SIP. Confirm the offered version, skipping, normal shutdown,
   About, recovery, repair and removal. Repeat with another higher signed
   version on the same installation.

The updater reads one bounded page of the [GitHub releases API](https://docs.github.com/en/rest/releases/releases#list-releases)
for `statisticsnorway/nadabas`. It chooses the highest complete pre-release
among the 50 most recent results, subject to the IT version pin. Keep the
current pre-release within that window. It constructs asset paths locally. The
list cannot authorize a workbook. Windows must verify the pinned SSB
catalog signer and [membership of the signed receipt](https://learn.microsoft.com/en-us/windows/win32/api/wintrust/ns-wintrust-wintrust_catalog_info).
The receipt must match the tag, workbook size, digest and trusted feed key.
The downloader cannot install an older version, and Skip applies only to
one version. An already staged release is reverified before any offline use.

Allow HTTPS to `api.github.com`, `github.com` and
`release-assets.githubusercontent.com`. The public list uses no token.
[GitHub limits anonymous traffic per IP](https://docs.github.com/en/rest/using-the-rest-api/rate-limits-for-the-rest-api).
Shared networks may need a later retry. A list failure with no usable
staged release keeps the installed workbook and reports an error on manual
checks. Closing or opening Excel never depends on the network.

## Rehearsing Setup 6.2.16.3

This section documents the original installer build. Skip it for workbook
releases. Use the original signed source for that build.

Use the approved source and signing procedure in [Release signing](RELEASE-SIGNING.md).
Use `python -m tools.prepare_native_016 <approved-015> <new-folder>/NADABAS.xlam`
with `--dry-run` first. Only two VBA modules and one language row change.
Excel must sign the copy and the saved modules must match the source.
Check the publisher and SHA-256 before approving the exact artifact.
Rebuilding or signing again changes the bytes and requires a fresh identity.

Run `tools/build_framework_pilot.ps1` with `-PackageVersion 6.2.16.3`,
`-Workbook` for the 6.02.014 recovery copy, `-BundledWorkbook` for the
approved 6.02.016, the 6.02.017 release directory, Inno compiler and
a new absolute output path. Supply the approved signing tool for a release
build. The ordinary unsigned installer refuses installation.

Run `tools/test_native_pilot.ps1` with `-BuildDirectory`,
`-WorkbookReleaseDirectory` (6.02.017), `-PreviousWorkbookReleaseDirectory`
(6.02.015), `-PreviousSignedPayload` (6.2.14.5), `-PreviousNativePayload`
(6.2.14.6) and `-Previous016Payload` (6.2.16.1).
The smoke installer uses a dedicated test registry subtree and an isolated
profile. Its tests do not create live shortcuts or start an automatic check.
The probe uses signed assets and a local HTTP fixture. Real desktop,
performance, network and Windows sign-in acceptance are separate.
