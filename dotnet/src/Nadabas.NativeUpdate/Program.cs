using System.Diagnostics;
using System.Net.Http;
using System.Windows.Forms;
using Microsoft.Win32;
using Nadabas.ExcelStartup;
using Nadabas.PackageUpdate;
using static Nadabas.PackageUpdate.WorkbookPilotStore;

namespace Nadabas.NativeUpdate;

internal static partial class Program
{
    private const string Preferences = @"HKEY_CURRENT_USER\Software\VB and VBA Program Settings\NADABAS\VersionUpdate";
    private const string Provider = @"SOFTWARE\Microsoft\Cryptography\OID\EncodingType 0\CryptSIPDllIsMyFileType2\{6E64D5BD-CEB0-4B66-B4A0-15AC71775C48}";

#if !NADABAS_TRIAL_017
    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length != 1 || args[0] is not ("install" or "automatic" or "check" or "restore")) return 2;
        var command = args[0];
        bool interactive = command is "check" or "restore";
        try
        {
            var root = Directory.GetParent(AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\'))!.FullName;
            var store = new WorkbookPilotStore(root, NativeBaseline, FrameworkWorkbookUpdates.TrustedKeys());
            if (command == "install")
            {
                store.Deploy(Operation.Install, ExcelClosed, VerifyPublisher);
                return 0;
            }
            if (command == "restore")
            {
                if (!ExcelClosed()) { Message("Save your work and close all Excel windows first."); return 1; }
                store.Deploy(Operation.Restore, ExcelClosed, VerifyPublisher);
                Message("NADABAS " + NativeBaseline + " restored. Pilot updates are paused.");
                return 0;
            }
            if (command == "automatic" && !AutomaticEnabled()) return 0;
            FrameworkDownloadStatus Download(string? retry = null) =>
                FrameworkWorkbookUpdates.Download(root, NativeBaseline, interactive,
                    CancellationToken.None, HttpHandler, (path, _) => VerifyPublisher(path), retry).GetAwaiter().GetResult();
            var result = Download();
            if (interactive && result.Status == "blocked" && result.Version == WorkbookPilotApproval.Version &&
                FrameworkWorkbookUpdates.MayActivate(result.Version))
            {
                var choice = MessageBox.Show(
                    "NADABAS " + result.Version + " did not start successfully last time. " +
                    "Download and verify it again? You can use Restore NADABAS in the Start menu if needed.",
                    "NADABAS", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (choice != DialogResult.Yes) return 0;
                result = Download(result.Version);
            }
            if (result.Status != "ready")
            {
                if (interactive) Message(result.Status switch
                {
                    "up-to-date" => "NADABAS " + store.Status().active + " is up to date on the pilot channel.",
                    "paused" => "Updates are paused after recovery.",
                    "disabled" => "Updates are disabled by policy.",
                    "checking" => "Another update check is running.",
                    "blocked" => "This update is blocked after a failed activation.",
                    _ => "Could not verify the update. Your installed add-in is unchanged. (" + result.Status + ")"
                });
                return result.Status is "up-to-date" or "deferred" or "checking" or "paused" or "disabled" ? 0 : 1;
            }

            if (!ExcelClosed())
            {
                if (interactive) Message("Update ready. Select OK, save your work and close all Excel windows. Reopen Excel after the update is installed.");
                var waiting = Stopwatch.StartNew();
                while (!ExcelClosed())
                {
                    if (waiting.Elapsed >= TimeSpan.FromHours(12)) return 0;
                    Thread.Sleep(1000);
                }
            }
            if (!interactive && !AutomaticEnabled()) return 0;
            var installed = store.Deploy(Operation.Update, ExcelClosed, VerifyPublisher, interactive);
            if (interactive) Message("Installed NADABAS " + installed + ". You can open Excel.");
            return 0;
        }
        catch (Exception)
        {
            // Never expose private paths, URLs, or credentials from the transport.
            if (interactive) Message("NADABAS could not finish. Close Excel and retry, or use Restore NADABAS.");
            return 1;
        }
    }

#endif

    private static void Message(string text) =>
        MessageBox.Show(text, "NADABAS", MessageBoxButtons.OK, MessageBoxIcon.Information);

    private static bool AutomaticEnabled() =>
        Registry.GetValue(Preferences, "ChecksEnabled", "1")?.ToString() != "0";

    private static HttpMessageHandler HttpHandler()
    {
        // Share the actual check day with the signed workbook's legacy weekly
        // reminder. Do not change the user's opt-in or latest public version.
        Registry.SetValue(Preferences, "LastCheckDay", ((int)DateTime.Today.ToOADate()).ToString(
            System.Globalization.CultureInfo.InvariantCulture));
        return new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false };
    }

    private static bool ExcelClosed()
    {
        var sessions = Process.GetProcessesByName("EXCEL");
        try { return sessions.Length == 0; }
        finally { foreach (var process in sessions) process.Dispose(); }
    }

    private static bool HasProvider(RegistryView view)
    {
        using var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view);
        using var provider = machine.OpenSubKey(Provider);
        return provider != null;
    }

    private static void VerifyPublisher(string path)
    {
        if (HasProvider(RegistryView.Registry32) || (Environment.Is64BitOperatingSystem && HasProvider(RegistryView.Registry64)))
        {
            PublisherTrust.Verify(path);
            return;
        }
        // The release workstation validated these exact Office files.
        // Never take this path after a failed Office signature check.
        PublisherTrust.Verify(typeof(Program).Assembly.Location);
        using var file = File.OpenRead(path);
        var digest = WorkbookRelease.Digest(Bytes(file, WorkbookRelease.MaxBytes));
        if (!IsApprovedWorkbook(digest))
            throw new IOException("Unapproved workbook.");
    }
}
