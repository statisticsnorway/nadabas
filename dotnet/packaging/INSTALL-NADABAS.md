# Install and update NADABAS for Excel

NADABAS Setup 6.2.19.2 installs workbook 6.02.019 and a separate updater.
If your organization already installed this version, go straight to
**Update NADABAS**. Future workbook updates do not require another installer.

## Install once

1. Use desktop Excel for Windows (2016 or later, 32-bit or 64-bit) and
   .NET Framework 4.8. Save your work and close all Excel windows.
2. Run the signed NADABAS installer from your organization using your normal
   Windows account. Follow the prompts. If your organization blocks the
   installer or the add-in, contact IT. Keep Office security settings in place.
3. Open Excel, choose **Blank workbook** and select **NADABAS > About** to
   confirm version **6.02.019** or a newer installed version.

## Update NADABAS

You receive stable releases by default. Only invited testers should turn on
preview updates under **Start > NADABAS > Update channel**. Use the same
shortcut to return to stable updates. This leaves the installed version in
place until a newer stable version is available.

When automatic checks are enabled, NADABAS checks after interactive setup
and when you sign in to Windows, at most once every six hours. Opening Excel
does not start a check. To check now, choose **Check for updates** in the
**Administration** group on the **NADABAS** tab or use
**Start > NADABAS > Check for updates**.

- Choose **OK** to install the verified update. Save your work and close
  all Excel windows normally. Wait for confirmation before reopening Excel.
  Check **NADABAS > About** to confirm the new version.
- Choose **Skip update** to skip only this version. You can still install
  it later using **Check for updates**.
- Close the prompt to decide later.

If you cancel a database save or a write fails, check the affected data
before retrying. Earlier changes may already have been saved.

If you cannot reach GitHub, keep working with the installed version and
try again later. You do not need to download any files yourself.

## Restore a previous version

Save your work, close Excel and choose **Start > NADABAS > Restore NADABAS**.
This restores a verified earlier version and pauses updates. Reopen Excel
and check **NADABAS > About**. Tell your support contact which version you
restored and what happened.

When you are ready, choose **Check for updates** and select **Yes** to
resume updates. Select **No** to stay on the restored version. Resuming
does not change your automatic check preferences or install a workbook.
If you need to return to the bundled 6.02.019 after restoring 6.02.018,
close Excel and run the signed Setup again.
