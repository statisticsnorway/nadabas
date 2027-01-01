# Workbook-only restart trial for 6.02.017

This is the historical, supervised procedure for 6.2.16.1 only.
For the integrated update prompt see [Native Excel add-in pilot](NATIVE-EXCEL-PILOT.md).
Setup 6.2.16.3 accepts the verified trial workbook in place. Do not run
the separate trial executable against that installation.

This trial changes only the version displayed by the signed 6.02.016
workbook. The GitHub prerelease tag is `compact-workbook-pilot-03`. Attach
only `NADABAS.xlam` and `workbook-v1.txt`. Keep it off Latest and leave
the previous prerelease unchanged.

## Scope

The signed 6.2.16.1 installation uses a fixed URL, version and SHA-256
for 6.02.015. Publishing 6.02.017 cannot change those embedded values.
Its normal Excel button and sign-in check still use the previous channel.
A separate, locally signed instance of the native updater starts the test
on demand. It uses the normal download code with the new tag and approval,
an isolated staging folder, and the existing signed 6.02.016 recovery copy.
It checks both publisher and feed trust and rechecks the selected release
after Excel exits. It does not replace the installed updater, change
registration or install a service.

The trial changes the active add-in and its recorded version. While it is
active, the original 6.2.16.1 maintenance tools reject its unfamiliar
workbook hash. Keep the trial tool locally and restore 6.02.016 with it
**before** using the original recovery, repair or uninstall commands.
This is a supervised test of download, signature validation and activation
on close. Automatic discovery of subsequent releases requires a separate
change to the installed updater.

## Operator preparation

1. From the approved, signed source use `python -m tools.prepare_native_017`
   with the exact signed 6.02.016 template and a new output named
   `NADABAS.xlam`. Run `--dry-run` first. Verify the Office signature and
   approve the final workbook identity before signing the release source.
2. Use `tools/prepare_verified_feed.py` on the final clean SSH-signed checkout
   with `--pilot-workbook`, the dedicated tag, the existing protected feed key,
   the external allowed signers file and a new output folder. Keep source
   verification evidence separate. Verify the result using
   `Nadabas.FeedSigning` with `-p:WorkbookTrial017=true` and
   `verify-pilot-approval`.
3. Build `Nadabas.NativeUpdate` in Release with
   `-p:WorkbookTrial017=true -p:RestoreLockedMode=true`. Authenticode sign and
   timestamp `Nadabas.Pilot017.exe`. Keep its configuration and Chaos.NaCl
   library beside it. The ordinary build retains its old approval.
4. Compile `tools/native_trial_probe.cs` with the Framework compiler and
   System.Net.Http. Pass a scratch directory, the signed 6.2.16.1 payload,
   the trial executable and the release asset directory. This fixture
   supplies the HTTP response bytes and the Excel session signals.
5. Publish the signed tag and the two verified assets as a prerelease.
   Check the published digests before running the trial.

## Desktop acceptance

1. Use a test PC with 6.2.16.1 and automatic checks enabled. Open Excel
   and confirm 6.02.016 in About. Keep Excel open.
2. Run `Nadabas.Pilot017.exe test` from the local trial folder. Confirm the
   test. Only after the verified message, select OK, save and close all
   Excel windows. Wait for installation confirmation before reopening Excel.
3. Confirm 6.02.017 in About. The updater does not force Excel to close
   or reopen. It waits for up to two hours after the verified message.
4. Close Excel. Run `Nadabas.Pilot017.exe restore` in the same folder.
   This works without downloading the workbook. Reopen Excel and confirm
   6.02.016. If interrupted, use the same restore command with Excel closed.
   Do not remove the original cached block or edit the journal manually.
