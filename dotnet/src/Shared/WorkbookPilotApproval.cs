using System.Security.Cryptography;

namespace Nadabas.PackageUpdate;

// This approval is compiled into both the signed restart helper and the XLL.
// The release workstation verifies the Office publisher before either is signed.
internal static class WorkbookPilotApproval
{
#if NADABAS_TRIAL_017 || NADABAS_NATIVE
    internal const string Version = "6.02.017";
    internal const string Hash = "34756EF3706C6EB40C1B5F6CCF81F673376508289AB842C165D9FE03FF846A30";
#else
    internal const string Version = "6.02.015";
    internal const string Hash = "B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F";
#endif

    internal static void RequireRelease(string version, string hash)
    {
        if (version != Version || hash != Hash)
            throw new IOException("This workbook is outside the approved pilot release.");
    }

    internal static void VerifyFile(Stream file)
    {
        using var sha = SHA256.Create();
        RequireRelease(Version, BitConverter.ToString(sha.ComputeHash(file)).Replace("-", ""));
    }
}
