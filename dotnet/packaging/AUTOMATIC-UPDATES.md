# Automatic workbook updates

Interactive Setup starts the separate updater. Silent Setup defers the check
until Windows sign-in. Further automatic checks run at sign-in when at least
six hours have elapsed since the last check. Opening Excel does not contact
GitHub. A manual check bypasses the timer and starts a new interval.

The updater uses HTTPS to reach `api.github.com`, `github.com` and
`release-assets.githubusercontent.com`. A failed check leaves the active
workbook available. The updater verifies the download before prompting, waits
for Excel to close after approval and checks it again before replacement.

## Policy

Machine policy is under `HKLM\Software\Policies\NADABAS\Updates`.
On 64-bit Windows, the updater reads the 64-bit registry view for both Excel
architectures.

| Value | Type | Behaviour |
| --- | --- | --- |
| `Enabled` | DWORD | Set to `0` to disable both automatic and manual updates. Defaults to `1`. |
| `Automatic` | DWORD | Set to `0` to allow manual checks only. Defaults to `1`. |
| `PinnedVersion` | REG_SZ | Restrict activation to an approved version. An empty value leaves the choice open. A pin cannot downgrade an installation. |

User preferences can disable automatic checks. They cannot override machine
policy. After a restore, updates remain paused. See the [user guide](INSTALL-NADABAS.md)
and [release verification procedure](WORKBOOK-UPDATES.md).
