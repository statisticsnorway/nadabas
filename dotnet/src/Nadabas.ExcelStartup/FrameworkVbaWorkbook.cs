using System.Security.Cryptography;

namespace Nadabas.ExcelStartup;

internal sealed class FrameworkVbaWorkbook : IDisposable
{
    internal const string FileName = "NADABAS.xlam";
#if NADABAS_602015
    internal const string Version = "6.02.015";
    private const string ApprovedHash = "B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F";
#elif NADABAS_602014
    internal const string Version = "6.02.014";
    private const string ApprovedHash = "ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08";
#else
    internal const string Version = "6.02.013";
    private const string ApprovedHash = "B51B3689F3391A6951DCB01533D93636BB9EC860FC6ECBE785C070E55EE6789A";
#endif

    private readonly FileStream lease;
    internal string Path { get; }
    internal string SelectedVersion { get; private set; } = Version;
#if NADABAS_COMPACT
    private Nadabas.PackageUpdate.WorkbookPilotStore? store;
    private FileStream? session;

    internal void Started() => store!.Started(SelectedVersion);
    internal void Failed() => store?.Failed(SelectedVersion);

    internal static FrameworkVbaWorkbook Select(string root)
    {
        var store = new Nadabas.PackageUpdate.WorkbookPilotStore(root, Version, FrameworkWorkbookUpdates.TrustedKeys());
        var restore = Nadabas.PackageUpdate.WorkbookPilotStore.Plain(System.IO.Path.Combine(root, "workbook-restore.request"));
        if (File.Exists(restore)) { store.Restore(); File.Delete(restore); }
        for (int attempt = 0; attempt < 3; attempt++)
        {
            var selection = store.Begin(FrameworkWorkbookUpdates.MayActivate);
            try
            {
                FrameworkVbaWorkbook book;
                if (selection.version == Version) book = Verify(root);
                else
                {
                    var file = store.VerifySlot(selection.version, out _);
                    book = new FrameworkVbaWorkbook(file.Name, file) { SelectedVersion = selection.version };
                }
                book.session = selection.session;
                book.store = store;
                return book;
            }
            catch
            {
                selection.session.Dispose();
                if (selection.version == Version) throw;
                store.Failed(selection.version);
            }
        }
        throw new IOException("Could not recover the installed workbook.");
    }
#endif

    private FrameworkVbaWorkbook(string path, FileStream lease)
    {
        Path = path;
        this.lease = lease;
    }

    internal static FrameworkVbaWorkbook Verify(string root)
    {
        string path = System.IO.Path.Combine(System.IO.Path.GetFullPath(root), FileName);
        StartupPayload.RequirePlainPath(path);
        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        try
        {
            using var sha = SHA256.Create();
            string hash = BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
            if (!string.Equals(hash, ApprovedHash, StringComparison.Ordinal))
                throw new IOException("Startup requires the verified NADABAS " + Version + " add-in: " + path);
            return new FrameworkVbaWorkbook(path, stream);
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        lease.Dispose();
#if NADABAS_COMPACT
        session?.Dispose();
#endif
    }
}
