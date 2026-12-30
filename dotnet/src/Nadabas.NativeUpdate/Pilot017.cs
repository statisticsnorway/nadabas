#if NADABAS_TRIAL_017
using System.Diagnostics;
using System.Net.Http;
using System.Windows.Forms;
using Microsoft.Win32;
using Nadabas.ExcelStartup;
using Nadabas.PackageUpdate;
using static Nadabas.PackageUpdate.WorkbookPilotStore;

namespace Nadabas.NativeUpdate
{
    // A one-off test for the installed 6.2.16.1 pilot. No installer, background
    // registration, command-line paths, custom URLs or replacement of its updater.
    internal static partial class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool restore = args.Length == 1 && args[0] == "restore";
            if (!restore && (args.Length != 1 || args[0] != "test")) return 2;
            try
            {
                PublisherTrust.Verify(typeof(Program).Assembly.Location);
                var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var registered = Registry.GetValue(
                    @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\{422C669C-57F7-4621-9BCC-ED484460CF62}_is1",
                    "InstallLocation", null) as string;
                var root = new[] { Path.Combine(local, "NADABAS", "Excel"), Path.Combine(local, "NADABAS-Loader-Test") }
                    .Single(path => string.Equals(path, registered?.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase));
                var keys = FrameworkWorkbookUpdates.TrustedKeys();
                var live = new WorkbookPilotStore(root, NativeBaseline, keys);
                live.RequirePilot016(restore, VerifyPublisher);
                if (restore)
                {
                    if (!ExcelClosed()) return Stop("Save your work and close Excel before restoring the pilot.");
                    live.SwitchTrial(null, ExcelClosed, VerifyPublisher);
                    Message("Restored NADABAS 6.02.016. You can open Excel.");
                    return 0;
                }

                if (ExcelClosed()) return Stop("Open Excel with NADABAS 6.02.016 first, then run the test again.");
                if (!AutomaticEnabled()) return Stop("Automatic checks are disabled in NADABAS.");
                UpdatePolicy.Read().RequireAllowed(false, WorkbookPilotApproval.Version);
                if (MessageBox.Show(
                    "Test the signed 6.02.017 prerelease when Excel closes? Use this tool's restore command " +
                    "to return to 6.02.016 before using the original repair, restore or uninstall commands.",
                    "NADABAS", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.Yes) return 0;

                // A separate cache keeps the installed helper from consuming a pending
                // release it cannot verify. Each test retrieves a fresh signed receipt.
                var trialRoot = Plain(Path.Combine(live.Cache, "pilot-017", Guid.NewGuid().ToString("N")));
                var trial = new WorkbookPilotStore(trialRoot, BundledVersion, keys);
                var result = FrameworkWorkbookUpdates.Download(trialRoot, BundledVersion, false,
                    CancellationToken.None, () => new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false },
                    (file, _) => VerifyPublisher(file)).GetAwaiter().GetResult();
                if (result.Status != "ready" || result.Version != WorkbookPilotApproval.Version)
                    return Stop("The signed release is not ready. The installed workbook is unchanged. (" + result.Status + ")");

                Message("6.02.017 verified. Select OK, save your work and close all Excel windows. " +
                    "Wait for the installation confirmation before reopening Excel.");
                var elapsed = Stopwatch.StartNew();
                while (!ExcelClosed())
                {
                    if (elapsed.Elapsed >= TimeSpan.FromHours(2)) return Stop("The test timed out. Run it again when ready.");
                    Thread.Sleep(500);
                }
                if (!AutomaticEnabled()) return Stop("Automatic checks are disabled in NADABAS.");
                live.SwitchTrial(trial, ExcelClosed, VerifyPublisher);
                Message("NADABAS 6.02.017 is installed. Open Excel and check NADABAS > About.");
                return 0;
            }
            catch (Exception)
            {
                return Stop("Could not complete the pilot. Verify the signed 6.2.16.1 installation and Excel status. " +
                    "Use the local pilot restore command to return to 6.02.016.");
            }
        }

        private static int Stop(string text)
        {
            Message(text);
            return 1;
        }
    }
}

namespace Nadabas.PackageUpdate
{
    internal sealed partial class WorkbookPilotStore
    {
        private const string InstalledHelper = "6B011509980A1576C0F408B466842080E7D8FBE434934CAF3D9AD430B9BAC963";

        private byte[] VerifiedFile(string folder, string name, string digest, Action<string> verify)
        {
            using var file = File.OpenRead(Plain(Path.Combine(root, folder, name)));
            var bytes = Bytes(file, WorkbookRelease.MaxBytes);
            if (WorkbookRelease.Digest(bytes) != digest) throw new IOException("Unexpected pilot component.");
            verify(file.Name);
            return bytes;
        }

        internal void RequirePilot016(bool restore, Action<string> verify)
        {
            using var gate = Gate();
            ValidateTrial(Read(), restore, verify);
        }

        private byte[] ValidateTrial(State state, bool restore, Action<string> verify)
        {
            if (state.Pending != "" || state.Trial != "" || state.Paused ||
                (state.Active != BundledVersion && !(restore && state.Active == WorkbookPilotApproval.Version)) ||
                (!restore && state.Blocked == WorkbookPilotApproval.Version))
                throw new IOException("Unexpected installed pilot state.");
            VerifiedFile("native", "Nadabas.NativeUpdate.exe", InstalledHelper, PublisherTrust.Verify);
            var recovery = VerifiedFile("native", "NADABAS.xlam", BundledDigest, verify);
            using var active = File.OpenRead(Plain(Path.Combine(root, "AddIn", "NADABAS.xlam")));
            var digest = WorkbookRelease.Digest(Bytes(active, WorkbookRelease.MaxBytes));
            if (digest != BundledDigest && !(restore && digest == WorkbookPilotApproval.Hash))
                throw new IOException("Unexpected active workbook.");
            return recovery;
        }

        internal void SwitchTrial(WorkbookPilotStore? trial, Func<bool> closed, Action<string> verify)
        {
            using var gate = Gate();
            if (!closed()) throw new IOException("Excel is open.");
            var state = Read();
            var bytes = ValidateTrial(state, trial == null, verify);
            var version = BundledVersion;
            if (trial != null)
            {
                version = WorkbookPilotApproval.Version;
                UpdatePolicy.Read().RequireAllowed(false, version);
                using var file = trial.VerifySlot(version, out var release);
                WorkbookPilotApproval.RequireRelease(release.Version, release.Hash);
                verify(file.Name);
                file.Position = 0;
                bytes = Bytes(file, WorkbookRelease.MaxBytes);
            }
            // Preserve every pre-test journal field except the active version so
            // that restore also recovers the old block and previous release.
            state.Active = version;
            ReplaceAndCommit(Plain(Path.Combine(root, "AddIn", "NADABAS.xlam")), bytes, state, closed);
        }
    }
}
#endif
