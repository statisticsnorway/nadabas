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
        if (args.Length != 1 || args[0] is not ("install" or "automatic" or "check" or "restore" or "verify-installed" or "channel")) return 2;
        var command = args[0];
        bool interactive = command is "check" or "restore" or "channel";
        bool reportFailure = interactive;
        try
        {
            var root = Directory.GetParent(AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\'))!.FullName;
            var store = new WorkbookPilotStore(root, NativeBaseline, FrameworkWorkbookUpdates.TrustedKeys());
            if (command == "verify-installed")
            {
                store.VerifyInstalled(VerifyPublisher);
                return 0;
            }
            if (command == "install")
            {
                store.Deploy(Operation.Install, ExcelClosed, VerifyPublisher);
                return 0;
            }
            if (command == "restore")
            {
                if (!ExcelClosed()) { Message("Save your work and close all Excel windows first."); return 1; }
                var restored = store.Deploy(Operation.Restore, ExcelClosed, VerifyPublisher);
                Message("NADABAS " + restored + " restored. Updates are paused.");
                return 0;
            }
            if (!interactive && !AutomaticEnabled()) return 0;
            using var check = store.TryBeginCheck();
            if (check == null)
            {
                if (interactive) Message("NADABAS is already checking for updates or waiting for Excel to close.");
                return 0;
            }
            if (command == "channel") return ChooseChannel();
            if (interactive && !ConfirmResume(store)) return 0;
            FrameworkDownloadStatus Download(string? retry = null) =>
                FrameworkWorkbookUpdates.Download(root, NativeBaseline, interactive,
                    CancellationToken.None, HttpHandler, (path, _) => VerifyPublisher(path), retry).GetAwaiter().GetResult();
            var result = Download();
            if (interactive && result.Status == "blocked" && result.Version != null &&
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
                    "up-to-date" => "NADABAS " + store.Status().active + " is up to date.",
                    "no-release" => "NADABAS " + result.Version + " is installed. No updates are available on this channel.",
                    "paused" => "Updates are paused after recovery.",
                    "disabled" => "Updates are disabled by policy.",
                    "checking" => "Another update check is running.",
                    "release-list" => "NADABAS could not check GitHub for updates. Your current version is unchanged. Try again later.",
                    "blocked" => "This update is blocked after a failed activation.",
                    _ => "Could not verify the update. Your installed add-in is unchanged. (" + result.Status + ")"
                });
                return result.Status is "up-to-date" or "no-release" or "deferred" or "checking" or "paused" or "disabled" or "skipped" ? 0 : 1;
            }

            if (!interactive && !AutomaticEnabled()) return 0;
            reportFailure = true;
            var version = result.Version ?? throw new IOException("No pending version.");
            var outcome = OfferUpdate(store, version, interactive, VerifyPublisher, UpdatePrompt.Show, ExcelClosed, WaitForExcel);
            if (outcome == "installed") Message("NADABAS " + version + " is installed. You can open Excel.");
            if (outcome == "disabled") Message("Automatic updates were disabled. Your installed add-in is unchanged.");
            if (outcome == "expired")
            {
                Message("Excel is still open. Your update is ready. Select Check for updates when you are ready to close Excel.");
            }
            return 0;
        }
        catch (Exception)
        {
            // Never expose private paths, URLs, or credentials from the transport.
            if (reportFailure) Message("NADABAS could not finish. Save your work, close Excel and use Start > NADABAS > Check for updates or Restore NADABAS.");
            return 1;
        }
    }

    private static bool ConfirmResume(WorkbookPilotStore store)
    {
        var status = store.Status();
        if (!status.paused || !UpdatePolicy.Read().Enabled) return true;
        var choice = MessageBox.Show(
            "Updates were paused after restoring NADABAS " + status.active + ".\n\n" +
            "Resume updates and check now? You can review each update before installing it.",
            "NADABAS", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
        if (choice != DialogResult.Yes) return false;
        store.Resume(status.active, VerifyPublisher);
        return true;
    }

    private static int ChooseChannel()
    {
        var policy = UpdatePolicy.Read();
        if (!policy.Enabled || !policy.AllowPreview)
        {
            Message("Your organization manages the update channel.");
            return 0;
        }
        var preview = !policy.IncludePreview;
        var question = preview
            ? "You receive stable updates only.\n\nInclude preview versions on this PC? " +
              "These versions are for testing. Use copies of workbooks and databases."
            : "Stop receiving preview updates on this PC?\n\nYour installed version will stay in place. " +
              "Future updates will be stable releases only.";
        if (MessageBox.Show(question, "NADABAS update channel", MessageBoxButtons.YesNo,
            MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return 0;
        Registry.SetValue(@"HKEY_CURRENT_USER\Software\NADABAS\Updates", "IncludePreview",
            preview ? 1 : 0, RegistryValueKind.DWord);
        Message(preview ? "Preview updates enabled. Select Check for updates to check now."
            : "You will receive stable updates only.");
        return 0;
    }

    internal static string OfferUpdate(WorkbookPilotStore store, string version, bool manual,
        Action<string> verify, Func<string, DialogResult> prompt, Func<bool> closed, Func<bool> wait)
    {
        if (!manual && store.Skipped(version)) return "skipped";
        UpdatePolicy.Read().RequireAllowed(manual, version);
        var preview = store.VerifyOffer(version, verify);
        var choice = prompt(preview ? version + " (preview)" : version);
        if (choice == DialogResult.No)
        {
            store.Skip(version);
            return "skipped";
        }
        if (choice != DialogResult.OK) return "later";
        if (!closed() && !wait()) return "expired";
        if (!manual && !AutomaticEnabled()) return "disabled";
        store.Deploy(Operation.Update, closed, verify, manual, version);
        return "installed";
    }

    private static bool WaitForExcel()
    {
        var waiting = Stopwatch.StartNew();
        while (!ExcelClosed())
        {
            if (waiting.Elapsed >= TimeSpan.FromHours(12)) return false;
            Thread.Sleep(1000);
        }
        return true;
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
        // The release workstation validated the Office publisher before signing.
        // Never take this path after a failed Office signature check.
        PublisherTrust.Verify(typeof(Program).Assembly.Location);
        using var file = File.OpenRead(path);
        var bytes = Bytes(file, WorkbookRelease.MaxBytes);
        if (IsApprovedWorkbook(WorkbookRelease.Digest(bytes))) return;
#if NADABAS_DISCOVERY
        VerifyPublishedCopy(path, bytes, FrameworkWorkbookUpdates.TrustedKeys());
#else
        throw new IOException("Unapproved workbook.");
#endif
    }
}
