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

    public void Dispose() => lease.Dispose();
}
