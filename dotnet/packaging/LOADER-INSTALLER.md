# Windows installer and migration

[Setup](INSTALL-NADABAS.md) installs for the current Windows user. The
default installation folder is `%LOCALAPPDATA%\NADABAS\Excel`. A registered
older location may be retained to keep its uninstall log and migration
journal together. The active file is `AddIn\NADABAS.xlam` under that folder.

The installer checks the Excel installation, requests that users close Excel
normally, and verifies the existing payload before migration. It preserves
unrelated Excel startup entries. The new installation registers the signed
workbook directly and installs a separate updater. It does not require a
startup XLL, a Windows service or a change to macro security.

### Maintenance

- Use **Restore NADABAS** to recover a verified workbook without network access.
  Recovery pauses updates.
- Setup can repair its own files and preserves a verified newer workbook.
- Uninstall through Windows to restore a migrated registration. Keep backups
  and the update cache available for support. Do not delete user workbooks
  or databases to resolve installation errors.

See [workbook releases](WORKBOOK-UPDATES.md) for the build inputs and
[automatic updates](AUTOMATIC-UPDATES.md) for policy settings.
