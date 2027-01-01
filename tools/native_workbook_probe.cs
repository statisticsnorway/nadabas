// Exercise the actual net48 updater against approved copies without running Excel.
using System;
using System.IO;
using System.Reflection;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

internal static class NativeWorkbookProbe
{
    private sealed class PilotFeed : HttpMessageHandler
    {
        private readonly byte[] receipt, book;
        internal int Requests;
        internal PilotFeed(byte[] receipt, byte[] book) { this.receipt = receipt; this.book = book; }
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            const string prefix = "https://github.com/statisticsnorway/nadabas/releases/download/compact-workbook-pilot-03/";
            Requests++;
            byte[] response;
            switch (request.RequestUri.AbsoluteUri)
            {
                case "https://api.github.com/repos/statisticsnorway/nadabas/releases?per_page=50":
                    response = System.Text.Encoding.UTF8.GetBytes("[" + Item("compact-workbook-pilot-03") + "]");
                    break;
                case prefix + "workbook-v1.txt": response = receipt; break;
                case prefix + "NADABAS.xlam": response = book; break;
                default: throw new IOException("Unexpected pilot request.");
            }
            return Task.FromResult(new HttpResponseMessage { Content = new ByteArrayContent(response) });
        }
    }

    private static string Item(string tag)
    {
        return "{\"draft\":false,\"prerelease\":true,\"tag_name\":\"" + tag + "\",\"assets\":[" +
            "{\"name\":\"workbook-v1.txt\",\"state\":\"uploaded\"}," +
            "{\"name\":\"workbook-v1.cat\",\"state\":\"uploaded\"}," +
            "{\"name\":\"NADABAS.xlam\",\"state\":\"uploaded\"}]}";
    }

    private static void CheckDiscovery(Assembly assembly)
    {
        var channel = assembly.GetType("Nadabas.PackageUpdate.PilotChannel", true);
        var select = channel.GetMethod("Select", Static);
        var next = Item("workbook-pilot-6.02.019");
        var newer = Item("workbook-pilot-6.02.020");
        var list = "[" + String.Join(",", new[] {
            next, Item("compact-workbook-pilot-03"), Item("workbook-pilot-6.02.018"),
            newer.Replace("\"draft\":false", "\"draft\":true"),
            newer.Replace("\"prerelease\":true", "\"prerelease\":false"),
            newer.Replace("workbook-v1.cat", "other.cat"), newer.Replace("uploaded", "new"),
            Item("workbook-pilot-6.02.099/../../other"), Item("V.6.02.100") }) + "]";
        Func<string, string> pick = pin =>
        {
            var release = select.Invoke(null, new object[] { System.Text.Encoding.UTF8.GetBytes(list), pin });
            return (string)channel.GetProperty("Number", Instance).GetValue(release, null);
        };
        if (pick(null) != "6.02.019" || pick("6.2.18.0") != "6.02.018")
            throw new Exception("Incorrect release selection.");
        Reject(() => select.Invoke(null, new object[] { System.Text.Encoding.UTF8.GetBytes("[]"), null }));
    }

    private static void CheckChannels(Assembly assembly)
    {
        var channel = assembly.GetType("Nadabas.PackageUpdate.PilotChannel", true);
        var select = channel.GetMethod("Select", Static);
        string stable = Item("workbook-stable-6.02.021").Replace("\"prerelease\":true", "\"prerelease\":false");
        var list = "[" + String.Join(",", new[] {
            stable, Item("workbook-preview-6.02.022"), Item("workbook-pilot-6.02.099"),
            Item("workbook-stable-6.02.098"), Item("workbook-preview-6.02.097").Replace("uploaded", "new"),
            stable.Replace("021", "096").Replace("workbook-v1.cat", "other.cat"),
            stable.Replace("021", "095").Replace("\"draft\":false", "\"draft\":true"),
            Item("workbook-preview-6.02.094/../../other") }) + "]";
        Func<bool, string, string> pick = (preview, pin) =>
        {
            var release = select.Invoke(null, new object[] { System.Text.Encoding.UTF8.GetBytes(list), pin, preview });
            return (string)channel.GetProperty("Number", Instance).GetValue(release, null);
        };
        if (pick(false, null) != "6.02.021" || pick(true, null) != "6.02.022" || pick(true, "6.2.21.0") != "6.02.021")
            throw new Exception("Unexpected channel selection.");
    }

    private const BindingFlags Static = BindingFlags.Static | BindingFlags.NonPublic;
    private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Reject(Action action)
    {
        try { action(); }
        catch (TargetInvocationException e) { if (e.GetBaseException() is IOException) return; throw; }
        throw new Exception("An unsafe deployment succeeded.");
    }

    private static void CheckButtons(Assembly assembly, string version)
    {
        var create = assembly.GetType("Nadabas.NativeUpdate.UpdatePrompt", true).GetMethod("CreateDialog", Static);
        using (var dialog = (Form)create.Invoke(null, new object[] { version }))
        {
            var layout = (TableLayoutPanel)dialog.Controls[0];
            var buttons = (FlowLayoutPanel)layout.Controls[1];
            var accept = (Button)buttons.Controls[0];
            var skip = (Button)buttons.Controls[1];
            if (!layout.Controls[0].Text.Contains(version) || buttons.Controls.Count != 2 ||
                accept.Text != "OK" || accept.DialogResult != DialogResult.OK || dialog.AcceptButton != accept ||
                skip.Text != "Skip update" || skip.DialogResult != DialogResult.No || dialog.CancelButton != null)
                throw new Exception("Unexpected update prompt actions.");
        }
    }

    private static void CheckSetup(Assembly assembly, string root)
    {
        const string recovery = "6.02.018", current = "6.02.019";
        CheckButtons(assembly, "6.02.020");
        CheckChannels(assembly);
        var type = assembly.GetType("Nadabas.PackageUpdate.WorkbookPilotStore", true);
        var operation = type.GetNestedType("Operation", BindingFlags.NonPublic);
        var keys = assembly.GetType("Nadabas.ExcelStartup.FrameworkWorkbookUpdates", true)
            .GetMethod("TrustedKeys", Static).Invoke(null, null);
        var store = Activator.CreateInstance(type, Instance, null, new object[] { root, recovery, keys }, null);
        var verify = (Action<string>)Delegate.CreateDelegate(typeof(Action<string>),
            assembly.GetType("Nadabas.NativeUpdate.Program", true).GetMethod("VerifyPublisher", Static));
        Func<string, Func<bool>, string> apply = (name, closed) => (string)type.GetMethod("Deploy", Instance)
            .Invoke(store, new object[] { Enum.Parse(operation, name), closed, verify, true, null });
        var target = Path.Combine(root, "AddIn", "NADABAS.xlam");
        var state = Path.Combine(root, "workbook-updates", "state");
        var original = File.ReadAllText(state);
        var bundled = File.ReadAllBytes(Path.Combine(root, "native", "NADABAS.xlam"));
        var baseline = File.ReadAllBytes(Path.Combine(root, "NADABAS.xlam"));
        Func<byte[], bool> active = bytes => System.Linq.Enumerable.SequenceEqual(File.ReadAllBytes(target), bytes);
        if (!original.StartsWith(current + "|", StringComparison.Ordinal) || !active(bundled))
            throw new Exception("Setup did not activate its approved workbook.");
        Reject(() => apply("Restore", () => false));
        int tries = 0;
        Reject(() => apply("Restore", () => ++tries == 1));
        if (!active(bundled) || File.ReadAllText(state) != original)
            throw new Exception("An open Excel session changed the installed version.");
        using (var locked = new FileStream(state + ".new", FileMode.CreateNew, FileAccess.Write, FileShare.None))
            Reject(() => apply("Restore", () => true));
        File.Delete(state + ".new");
        if (!active(bundled) || File.ReadAllText(state) != original)
            throw new Exception("An interrupted state write changed the active file.");
        if (apply("Restore", () => true) != recovery || !active(baseline) || !File.ReadAllText(state).EndsWith("|1"))
            throw new Exception("Offline restore failed.");
        var resume = type.GetMethod("Resume", Instance);
        Reject(() => resume.Invoke(store, new object[] { current, verify }));
        resume.Invoke(store, new object[] { recovery, verify });
        if (!active(baseline) || !File.ReadAllText(state).EndsWith("|0"))
            throw new Exception("Resume failed.");
        if (apply("Install", () => true) != current || !active(bundled))
            throw new Exception("Reinstall failed.");
        Console.WriteLine("Verified update prompt, catalog discovery, open Excel, interruption, restore and repair.");
    }

    [STAThread]
    private static void Main(string[] args)
    {
        string root = args[0];
        var assembly = Assembly.LoadFrom(Path.Combine(root, "native", "Nadabas.NativeUpdate.exe"));
        if (args.Length == 1) { CheckSetup(assembly, root); return; }
        string release = args[1];
        var type = assembly.GetType("Nadabas.PackageUpdate.WorkbookPilotStore", true);
        var operation = type.GetNestedType("Operation", BindingFlags.NonPublic);
        var keys = assembly.GetType("Nadabas.ExcelStartup.FrameworkWorkbookUpdates", true)
            .GetMethod("TrustedKeys", Static).Invoke(null, null);
        var store = Activator.CreateInstance(type, Instance, null, new object[] { root, "6.02.014", keys }, null);
        var verify = (Action<string>)Delegate.CreateDelegate(typeof(Action<string>),
            assembly.GetType("Nadabas.NativeUpdate.Program", true).GetMethod("VerifyPublisher", Static));
        var stage = type.GetMethod("Stage", Instance);
        var deploy = type.GetMethod("Deploy", Instance);
        var target = Path.Combine(root, "AddIn", "NADABAS.xlam");
        var bytes = File.ReadAllBytes(Path.Combine(release, "NADABAS.xlam"));
        var receipt = File.ReadAllBytes(Path.Combine(release, "workbook-v1.txt"));
        var baseline = File.ReadAllBytes(Path.Combine(root, "NADABAS.xlam"));
        Action<byte[]> require = expected =>
        {
            if (!System.Linq.Enumerable.SequenceEqual(File.ReadAllBytes(target), expected))
                throw new Exception("Unexpected active workbook.");
        };
        const string version = "6.02.017";
        CheckButtons(assembly, version);
        CheckDiscovery(assembly);
        Action<string, Func<bool>> apply = (name, closed) =>
            deploy.Invoke(store, new object[] { Enum.Parse(operation, name), closed, verify, true, version });
        Func<bool> idle = () => true;
        var bundled = File.ReadAllBytes(Path.Combine(root, "native", "NADABAS.xlam"));
        require(bundled);
        var altered = (byte[])bytes.Clone();
        altered[7] ^= 1;
        Reject(() => stage.Invoke(store, new object[] { receipt, altered, verify }));
        var badReceipt = (byte[])receipt.Clone();
        badReceipt[0] ^= 1;
        Reject(() => stage.Invoke(store, new object[] { badReceipt, bytes, verify }));
        Action<string> denied = p => { throw new IOException("Fixture publisher rejection."); };
        Reject(() => stage.Invoke(store, new object[] { receipt, bytes, denied }));
        var feed = new PilotFeed(receipt, bytes);
        var download = assembly.GetType("Nadabas.ExcelStartup.FrameworkWorkbookUpdates", true).GetMethod("Download", Static);
        Func<HttpMessageHandler> client = () => feed;
        Action<string, CancellationToken> publisher = (path, token) => verify(path);
        Func<bool, string, string> check = (manual, retry) =>
        {
            var task = (Task)download.Invoke(null, new object[] { root, "6.02.014", manual, CancellationToken.None, client, publisher, retry });
            task.GetAwaiter().GetResult();
            var result = task.GetType().GetProperty("Result").GetValue(task, null);
            return (string)result.GetType().GetProperty("Status", Instance).GetValue(result, null);
        };
        Func<string> automatic = () => check(false, null);
        string cache = Path.Combine(root, "workbook-updates");
        var state = Path.Combine(cache, "state");
        var acquire = type.GetMethod("TryBeginCheck", Instance);
        using (var owner = (FileStream)acquire.Invoke(store, null))
            if (owner == null || acquire.Invoke(store, null) != null)
                throw new Exception("Two update checks could own the same dialog.");
        using (var next = (FileStream)acquire.Invoke(store, null))
            if (next == null) throw new Exception("A closed check prevented retry.");

        File.WriteAllText(state, "6.02.016|6.02.014|||6.02.015|0");
        File.WriteAllBytes(Path.Combine(cache, "last-check"), BitConverter.GetBytes(DateTime.UtcNow.Ticks));
        if (automatic() != "ready" || automatic() != "ready" || feed.Requests != 3)
            throw new Exception("Automatic signed update did not stage exactly once.");
        var offer = assembly.GetType("Nadabas.NativeUpdate.Program", true).GetMethod("OfferUpdate", Static);
        int prompts = 0;
        Func<bool, DialogResult, Func<bool>, Func<bool>, string> choose = (manual, choice, closed, wait) =>
        {
            Func<string, DialogResult> answer = offered =>
            {
                if (offered != version) throw new Exception("Wrong update version displayed.");
                prompts++;
                return choice;
            };
            return (string)offer.Invoke(null, new object[] { store, version, manual, verify, answer, closed, wait });
        };
        Func<bool> never = () => { throw new Exception("Unexpected Excel wait."); };
        if (choose(false, DialogResult.Cancel, never, never) != "later" ||
            choose(false, DialogResult.No, never, never) != "skipped" ||
            choose(false, DialogResult.OK, never, never) != "skipped" || prompts != 2 ||
            automatic() != "deferred" || feed.Requests != 3 ||
            File.ReadAllText(state) != "6.02.016|6.02.014|||6.02.015|0")
            throw new Exception("Dismiss or skip failed.");
        require(bundled);
        Reject(() => apply("Update", idle));
        var throttle = Path.Combine(cache, "last-check-pilot-channel");
        File.Delete(throttle);
        feed = new PilotFeed(receipt, bytes);
        if (automatic() != "skipped" || feed.Requests != 1)
            throw new Exception("A skipped release was downloaded again.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, null) != "ready" || feed.Requests != 3)
            throw new Exception("Manual check could not offer the skipped release.");
        if (choose(true, DialogResult.OK, () => false, () => false) != "expired")
            throw new Exception("An open Excel session was ignored.");
        require(bundled);
        Reject(() => deploy.Invoke(store, new object[] { Enum.Parse(operation, "Update"), idle, verify, true, "6.02.015" }));
        Reject(() => apply("Update", () => false));
        int checks = 0;
        Reject(() => apply("Update", () => ++checks == 1));
        require(bundled);
        string slot = Path.Combine(cache, version, "NADABAS.xlam");
        File.WriteAllBytes(slot, altered);
        int before = prompts;
        Reject(() => choose(true, DialogResult.OK, idle, never));
        if (prompts != before) throw new Exception("Offered a tampered workbook.");
        Reject(() => apply("Update", idle));
        File.WriteAllBytes(slot, bytes);
        require(bundled);
        using (File.Open(Path.Combine(cache, "state.new"), FileMode.CreateNew, FileAccess.Write, FileShare.None))
            Reject(() => apply("Update", idle));
        require(bundled);
        File.Delete(Path.Combine(cache, "state.new"));
        bool exited = false;
        if (choose(true, DialogResult.OK, () => exited, () => exited = true) != "installed")
            throw new Exception("Accepted update did not run on close.");
        require(bytes);
        if (automatic() != "deferred" || feed.Requests != 3) throw new Exception("Needless automatic check.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, null) != "up-to-date" || feed.Requests != 1)
            throw new Exception("The active version was offered again.");
        apply("Install", idle);
        require(bytes);
        Reject(() => apply("Restore", () => false));
        apply("Restore", idle);
        require(bundled);
        if (automatic() != "paused") throw new Exception("Pause ignored.");
        stage.Invoke(store, new object[] { receipt, bytes, verify });
        Reject(() => apply("Update", idle));
        require(bundled);
        if (File.ReadAllText(state) != "6.02.016||||6.02.015|1")
            throw new Exception("Restore did not pause updates.");
        apply("Restore", idle);
        require(baseline);
        const string blocked = "6.02.014||||6.02.017|0";
        File.WriteAllText(state, blocked);
        File.Delete(Path.Combine(cache, "skip-" + version));
        File.Delete(throttle);
        feed = new PilotFeed(receipt, bytes);
        if (automatic() != "blocked" || feed.Requests != 2 || check(false, version) != "blocked")
            throw new Exception("Automatic check retried a blocked version.");
        if (automatic() != "deferred" || feed.Requests != 2) throw new Exception("Throttle failed.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, null) != "blocked" || feed.Requests != 2 || File.ReadAllText(state) != blocked)
            throw new Exception("Manual check bypassed the confirmation.");
        feed = new PilotFeed(receipt, altered);
        if (check(true, version) == "ready" || File.ReadAllText(state) != blocked)
            throw new Exception("Damaged download cleared the block.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, version) != "ready" || feed.Requests != 3)
            throw new Exception("Verified retry failed.");
        require(baseline);
        apply("Update", idle);
        require(bytes);
        Console.WriteLine("Verified one offer, dismiss, skip, manual retry, OK, session races, tamper rejection, recovery and pause.");
    }
}
