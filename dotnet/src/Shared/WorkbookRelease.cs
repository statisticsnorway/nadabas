using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Chaos.NaCl;

namespace Nadabas.PackageUpdate;

// The routing decision is covered by the receipt signature and publisher catalog.
internal sealed class WorkbookRelease
{
#if NADABAS_TRIAL_017 || NADABAS_NATIVE
    internal const string Tag = "compact-workbook-pilot-03";
#else
    internal const string Tag = "compact-workbook-pilot-02";
#endif
    internal const string DirectoryUrl = "https://github.com/statisticsnorway/nadabas/releases/download/" + Tag + "/";
    internal const string Receipt = "workbook-v1.txt";
    internal const int MaxBytes = 16 * 1024 * 1024;
    private const string Format = "NADABAS-Workbook-Pilot/1";
    private const string StableHeader = "NADABAS-Workbook/2/stable";
    private const string PreviewHeader = "NADABAS-Workbook/2/preview";
    internal const string StablePrefix = "workbook-stable-";
    internal const string PreviewPrefix = "workbook-preview-";
    internal enum Track { Legacy, Stable, Preview }
    internal Track Channel { get; }
    internal string Version { get; }
    internal int Length { get; }
    internal string Hash { get; }
    private readonly byte[] signature, publicKey;

    private WorkbookRelease(string[] lines, byte[] key)
    {
        Channel = lines[0] switch
        {
            Format => Track.Legacy,
            StableHeader => Track.Stable,
            PreviewHeader => Track.Preview,
            _ => throw new IOException("Unsupported workbook release.")
        };
        Version = RequireVersion(lines[1]);
        if (!int.TryParse(lines[2], NumberStyles.None, CultureInfo.InvariantCulture, out var size) || size < 1 || size > MaxBytes)
            throw new IOException("Invalid workbook size.");
        Length = size;
        Hash = lines[3];
        if (!Regex.IsMatch(Hash, @"\A[0-9A-F]{64}\z")) throw new IOException("Invalid workbook digest.");
#if NADABAS_DISCOVERY
        // The first supported prerelease predates signed Windows catalogs.
        // Later releases also require a publisher-signed catalog in the store.
        if (System.Version.Parse(Version) <= System.Version.Parse(WorkbookPilotApproval.Version))
            WorkbookPilotApproval.RequireRelease(Version, Hash);
#elif NADABAS_PILOT_REPAIR
        WorkbookPilotApproval.RequireRelease(Version, Hash);
#endif
        signature = Convert.FromBase64String(lines[4]);
        if (signature.Length != 64) throw new IOException("Invalid workbook signature.");
        publicKey = key;
    }

    internal static string RequireVersion(string version) =>
        Regex.IsMatch(version, @"\A[1-9][0-9]?\.[0-9]{2}\.[0-9]{3}\z") ? version : throw new IOException("Invalid workbook version.");

    internal static string Digest(byte[] bytes)
    {
        using var hash = SHA256.Create();
        return BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", "");
    }

    internal static byte[] Sign(string version, byte[] bytes, byte[] signingKey, Track channel = Track.Legacy)
    {
        var header = channel switch
        {
            Track.Stable => StableHeader,
            Track.Preview => PreviewHeader,
            Track.Legacy => Format,
            _ => throw new IOException("Unsupported release channel.")
        };
        var body = string.Join("\n", header, RequireVersion(version), bytes.Length.ToString(CultureInfo.InvariantCulture),
            Digest(bytes), Convert.ToBase64String(Ed25519.Sign(bytes, signingKey)));
        return Encoding.ASCII.GetBytes(body + "\n" + Convert.ToBase64String(Ed25519.Sign(Encoding.ASCII.GetBytes(body), signingKey)));
    }

    internal static WorkbookRelease Read(byte[] receipt, IEnumerable<string> keys)
    {
        if (receipt.Length > 1024 || receipt.Any(b => b > 127)) throw new IOException("Invalid workbook release record.");
        var lines = Encoding.ASCII.GetString(receipt).Split('\n');
        if (lines.Length != 6) throw new IOException("Unsupported workbook release.");
        var signed = Encoding.ASCII.GetBytes(string.Join("\n", lines.Take(5)));
        var proof = Convert.FromBase64String(lines[5]);
        var key = keys.Select(Convert.FromBase64String).FirstOrDefault(k =>
            proof.Length == 64 && k.Length == 32 && Ed25519.Verify(proof, signed, k));
        return key == null ? throw new IOException("Workbook release signature rejected.") : new WorkbookRelease(lines, key);
    }

    internal void Verify(byte[] bytes)
    {
        if (bytes.Length != Length || Digest(bytes) != Hash || !Ed25519.Verify(signature, bytes, publicKey))
            throw new IOException("Workbook differs from the signed release.");
    }
}
