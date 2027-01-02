# NADABAS for Excel on Windows

The signed per-user installer registers `NADABAS.xlam` directly in 32-bit or
64-bit desktop Excel. The separate .NET Framework 4.8 updater verifies workbook
releases, waits for Excel to close and preserves a verified recovery version.
Launching Excel does not start a network check.

- [Installation, policy, signing and release procedures](packaging/README.md)
- [Developer environment and automated checks](../docs/developer-guide/dotnet-local-setup.md)

The optional diagnostic tool uses the development SDK. From the `dotnet`
directory, build the solution in Release configuration before running it.

## Diagnostic contract, version 1

```powershell
dotnet run --project src/Nadabas.Setup -c Release --no-build -- diagnose --addin-directory "C:\My NADABAS AddIns"
```

The optional path must be absolute. The default is the conventional current-user
`%APPDATA%\Microsoft\AddIns` directory, not a confirmed Excel
`Application.UserLibraryPath`. Custom locations must be supplied explicitly.
Only the immediate directory is enumerated. XLAM files are identified by the
existing installer filename convention; their contents are not opened.

The built executable writes JSON to stdout, with `schemaVersion`, `toolVersion`,
`operatingSystem`, `processArchitecture`, `complete` and `findings`. Each finding
has `id`, `status`, `evidence` and an optional `value`. Registry view names and
the tool's process architecture must not be interpreted as Excel bitness.

| Status | Meaning |
|---|---|
| `observed` | File candidate or registration found, not a functional verification. |
| `not-found` | Not found in this particular location or registry view. |
| `warning` | Multiple candidate add-ins need review. |
| `not-tested` | Requires a separate functional check. |
| `error` | An inventory operation failed, for example access was denied. |
| `unsupported` | Windows registry inventory cannot run on this OS. |

Exit codes: `0` means inventory completed, **not installation readiness**;
`1` means inventory was incomplete; `2` means invalid arguments (stderr, no
JSON report). Missing registrations are observations, not fatal errors.
`complete` is false for `error` or `unsupported`. Reports include local paths;
review them before sharing and store saved reports under ignored `artifacts/`.

On Windows, the tool reads only Excel App Paths and ACE 12.0/16.0 ProgID
registrations in applicable registry views. It does not read NADABAS database
settings or credentials, start Excel, contact a server, change trust settings,
verify signatures, register add-ins, install drivers, or mutate files/registry.
The tool does not determine SQL connectivity or the installed NADABAS version.
