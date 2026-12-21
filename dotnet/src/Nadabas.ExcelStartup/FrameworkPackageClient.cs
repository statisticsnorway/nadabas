#if NADABAS_EXCEL_UPDATES
using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using ExcelDna.Integration;

namespace Nadabas.ExcelStartup;

[DataContract]
internal sealed class FrameworkDownloadStatus
{
    [DataMember] internal string? Status { get; set; }
    [DataMember] internal string? Version { get; set; }
}

internal sealed class FrameworkPackageClient
{
    private readonly string root;
    internal FrameworkPackageClient(string root) => this.root = root;

    internal FrameworkDownloadStatus Check(bool manual, CancellationToken token)
    {
#if NADABAS_COMPACT
        return FrameworkWorkbookUpdates.Check(root, manual, token).GetAwaiter().GetResult();
#else
        string output = Run("check-download", manual ? " --manual" : "", token);
        using var content = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(output));
        return (FrameworkDownloadStatus?)new DataContractJsonSerializer(typeof(FrameworkDownloadStatus)).ReadObject(content)
            ?? throw new IOException("Missing update status.");
#endif
    }

#if NADABAS_COMPACT
    internal void VerifyWorkbookPublisher(string path, CancellationToken token)
    {
#if NADABAS_PILOT_REPAIR
        // A registered Office provider must accept the workbook. A failed
        // signature check must never select the no-provider approval path.
        bool hasLocalProvider = HasOfficeProvider(Microsoft.Win32.RegistryView.Default);
        bool canUseNativeProvider = Environment.Is64BitOperatingSystem && !Environment.Is64BitProcess &&
            HasOfficeProvider(Microsoft.Win32.RegistryView.Registry64);
        if (!hasLocalProvider && !canUseNativeProvider)
        {
            VerifyPilotApproval(path, token);
            return;
        }
#endif
        try { Nadabas.PackageUpdate.PublisherTrust.Verify(path); }
        catch (IOException) when (Environment.Is64BitOperatingSystem && !Environment.Is64BitProcess)
        {
            // Office signature providers can differ between registry views. The native
            // Windows helper must independently validate the same leased file and signer.
            if (Run("verify-workbook", " \"" + path + "\"", token).Trim() != "publisher-verified")
                throw new IOException("Windows could not verify the workbook publisher.");
        }
    }
#if NADABAS_PILOT_REPAIR
    private static bool HasOfficeProvider(Microsoft.Win32.RegistryView view)
    {
        using var machine = Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, view);
        using var provider = machine.OpenSubKey(
            @"SOFTWARE\Microsoft\Cryptography\OID\EncodingType 0\CryptSIPDllIsMyFileType2\{6E64D5BD-CEB0-4B66-B4A0-15AC71775C48}");
        return provider != null;
    }

    private void VerifyPilotApproval(string path, CancellationToken token)
    {
        // The build checks the helper's approval before pinning its signed bytes.
        // Some Office policies prohibit starting a child process from Excel.
        token.ThrowIfCancellationRequested();
        using var helper = OpenHelper();
        RequireHelperHash(helper);
        Nadabas.PackageUpdate.PublisherTrust.Verify(helper.Name);
        token.ThrowIfCancellationRequested();
        using var book = File.OpenRead(path);
        Nadabas.PackageUpdate.WorkbookPilotApproval.VerifyFile(book);
    }
#endif
#endif

    internal bool CanRestart()
    {
        var processes = Process.GetProcessesByName("EXCEL");
        try { if (processes.Length != 1) return false; }
        finally { foreach (var process in processes) process.Dispose(); }
        dynamic excel = ExcelDnaUtil.Application;
        foreach (dynamic book in excel.Workbooks)
            if (!(bool)book.IsAddin && !(bool)book.Saved) return false;
        return true;
    }

    internal void PrepareRestart(CancellationToken token)
    {
        using var excel = Process.GetCurrentProcess();
        var arguments = " " + excel.Id.ToString(CultureInfo.InvariantCulture) + " " +
            excel.StartTime.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture);
        if (Run("prepare-excel-restart", arguments, token).Trim() != "restart-helper-ready")
            throw new IOException("The updater did not acknowledge the Excel restart.");
    }

    private FileStream OpenHelper()
    {
        var path = Path.Combine(root, "updater", "Nadabas.PackageUpdate.exe");
        StartupPayload.RequirePlainPath(path);
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
    }

    private static void RequireHelperHash(FileStream lease)
    {
        using var sha = SHA256.Create();
        var actual = BitConverter.ToString(sha.ComputeHash(lease)).Replace("-", "");
        var expected = typeof(FrameworkPackageClient).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>()
            .Single(a => a.Key == "NadabasUpdateHelperSha256").Value;
        if (!string.Equals(actual, expected, StringComparison.OrdinalIgnoreCase))
            throw new IOException("The installed update helper has changed.");
    }

    private string Run(string command, string suffix, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        using var lease = OpenHelper();
        RequireHelperHash(lease);
        var start = new ProcessStartInfo(lease.Name, command + " \"" + root + "\"" + suffix)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true
        };
        using var child = Process.Start(start) ?? throw new IOException("Could not start the updater.");
#if NADABAS_COMPACT
        if (command == "prepare-excel-restart")
        {
            var acknowledgement = child.StandardOutput.ReadLineAsync();
            if (acknowledgement.Wait(10000, token) && acknowledgement.Result == "restart-helper-ready")
                return acknowledgement.Result;
            if (!child.HasExited) child.Kill();
            throw new IOException("Excel restart was not acknowledged.");
        }
#endif
        var output = child.StandardOutput.ReadToEndAsync();
        var errors = child.StandardError.ReadToEndAsync();
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(TimeSpan.FromMinutes(4));
        try
        {
            while (!child.WaitForExit(200)) deadline.Token.ThrowIfCancellationRequested();
            Task.WaitAll(output, errors);
            if (child.ExitCode != 0) throw new IOException("The update helper reported an error.");
            return output.Result;
        }
        finally
        {
            if (!child.HasExited) child.Kill();
        }
    }
}
#endif
