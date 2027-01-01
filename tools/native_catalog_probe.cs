// Windows-only rehearsal of the catalog verifier in the actual installed helper.
// Compile with the Framework csc.exe for /platform:x86 and /platform:x64.
using System;
using System.IO;
using System.Reflection;

internal static class NativeCatalogProbe
{
    private static void Main(string[] args)
    {
        if (args.Length != 2) throw new ArgumentException("Supply a helper executable and release directory.");
        var helper = Assembly.LoadFrom(Path.GetFullPath(args[0]));
        var method = helper.GetType("Nadabas.PackageUpdate.PublisherTrust", true)
            .GetMethod("VerifyCatalog", BindingFlags.NonPublic | BindingFlags.Static);
        var verify = (Action<string, FileStream>)Delegate.CreateDelegate(typeof(Action<string, FileStream>), method);
        var catalog = Path.GetFullPath(Path.Combine(args[1], "workbook-v1.cat"));
        var receipt = Path.GetFullPath(Path.Combine(args[1], "workbook-v1.txt"));
        using (var proof = File.OpenRead(receipt)) verify(catalog, proof);
        var copy = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".txt");
        using (var altered = new FileStream(copy, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.Read, 4096, FileOptions.DeleteOnClose))
        {
            var bytes = File.ReadAllBytes(receipt);
            bytes[0] ^= 1;
            altered.Write(bytes, 0, bytes.Length);
            altered.Flush(true);
            try { verify(catalog, altered); }
            catch (IOException)
            {
                Console.WriteLine("Verified SSB catalog and rejected modified receipt ({0}-bit).", IntPtr.Size * 8);
                return;
            }
            throw new Exception("Catalog approved a different receipt.");
        }
    }
}
