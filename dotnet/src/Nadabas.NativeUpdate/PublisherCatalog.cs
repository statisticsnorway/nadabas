#if NADABAS_DISCOVERY
using System.Runtime.InteropServices;

namespace Nadabas.PackageUpdate;

internal static partial class PublisherTrust
{
    // WTD_CHOICE_CATALOG checks membership of the open receipt in this
    // specific catalog. VerifyTrust pins the signer from Windows' trust state.
    internal static void VerifyCatalog(string catalog, FileStream receipt)
    {
        using var lease = File.OpenRead(WorkbookPilotStore.Plain(catalog));
        if (lease.Length is 0 or > PilotChannel.CatalogLimit) throw new IOException("Invalid release catalog.");
        receipt.Position = 0;
        var member = WorkbookRelease.Digest(WorkbookPilotStore.Bytes(receipt, 1024));
        receipt.Position = 0;
        if (!CryptCATAdminAcquireContext2(out var admin, IntPtr.Zero, "SHA256", IntPtr.Zero, 0))
            throw new IOException("Windows catalog verification is unavailable.");
        try
        {
            var info = new CatalogInfo
            {
                Size = (uint)Marshal.SizeOf<CatalogInfo>(),
                Catalog = lease.Name,
                Tag = member,
                Member = receipt.Name,
                Handle = receipt.SafeFileHandle.DangerousGetHandle(),
                Admin = admin
            };
            var pointer = Marshal.AllocHGlobal(Marshal.SizeOf<CatalogInfo>());
            try
            {
                Marshal.StructureToPtr(info, pointer, false);
                try { VerifyTrust(pointer, 2); }
                finally { Marshal.DestroyStructure<CatalogInfo>(pointer); }
            }
            finally { Marshal.FreeHGlobal(pointer); }
        }
        finally
        {
            GC.KeepAlive(receipt);
            CryptCATAdminReleaseContext(admin, 0);
        }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct CatalogInfo
    {
        public uint Size, Version;
        public string Catalog, Tag, Member;
        public IntPtr Handle, Hash;
        public uint HashSize;
        public IntPtr Context, Admin;
    }

    [DllImport("wintrust.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern bool CryptCATAdminAcquireContext2(out IntPtr admin, IntPtr subsystem, string algorithm, IntPtr policy, uint flags);

    [DllImport("wintrust.dll", ExactSpelling = true)]
    private static extern bool CryptCATAdminReleaseContext(IntPtr admin, uint flags);
}
#endif
