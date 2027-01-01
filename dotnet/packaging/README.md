# NADABAS for Excel

Users install the signed Windows Setup once. Excel opens the add-in directly.
The separate updater downloads signed workbook releases and waits for Excel to
close before replacing the active file.

| Audience | Guide |
| --- | --- |
| Excel users | [Install, update and restore NADABAS](INSTALL-NADABAS.md) |
| IT support | [Automatic updates](AUTOMATIC-UPDATES.md) and [Excel architecture](EXCEL-ARCHITECTURE.md) |
| Maintainers | [Installer and migration](LOADER-INSTALLER.md) and [workbook releases](WORKBOOK-UPDATES.md) |
| Release operators | [Signing and recovery](RELEASE-SIGNING.md) and [SSH setup](SSH-SETUP.md) |

### Inno Setup

The Windows installer uses [Inno Setup](https://jrsoftware.org/inno-setup).
The [license for version 7.1.0](https://raw.githubusercontent.com/jrsoftware/issrc/is-7_1_0/license.txt)
permits redistribution. Retain the original copyright notices and website
addresses in the binaries. Identify any changes to Inno Setup itself.
The [publisher's licensing FAQ](https://jrsoftware.org/inno-setup/purchase)
distinguishes compiling an installer from running a finished Setup program.
