# Excel architecture and distribution

NADABAS for Excel uses one Windows installer and a shared VBA add-in for
32-bit and 64-bit desktop Excel. Setup checks the installed Excel executable
and its architecture. It registers one workbook in the user's Office 16.0
Excel options. The .NET Framework 4.8 updater runs outside Excel.

Excel loads the same `NADABAS.xlam` on both architectures. Use `PtrSafe`
and pointer-sized types for VBA declarations that handle native pointers.
Keep fixed-width integer fields at their documented size. Database providers
loaded by Excel must match the architecture of Excel, even on 64-bit Windows.

Older installations may contain a compiled XLL. During migration, use the
registered Excel architecture to identify the previous components. Resolve
conflicting registrations before replacing files. The [installer](LOADER-INSTALLER.md)
keeps an existing migration journal with the installation.
