// Exercise the actual net48 updater against approved copies without running Excel.
using System;
using System.IO;
using System.Reflection;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;

internal static class NativeWorkbookProbe
{
    private sealed class PilotFeed : HttpMessageHandler
    {
        private readonly byte[] receipt, book;
        internal int Requests;
        internal PilotFeed(byte[] receipt, byte[] book) { this.receipt = receipt; this.book = book; }
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            const string prefix = "https://github.com/statisticsnorway/nadabas/releases/download/compact-workbook-pilot-02/";
            bool first = ++Requests == 1;
            if (request.RequestUri.AbsoluteUri != prefix + (first ? "workbook-v1.txt" : "NADABAS.xlam"))
                throw new IOException("Unexpected pilot request.");
            return Task.FromResult(new HttpResponseMessage { Content = new ByteArrayContent(first ? receipt : book) });
        }
    }

    private const BindingFlags Static = BindingFlags.Static | BindingFlags.NonPublic;
    private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;

    private static void Reject(Action action)
    {
        try { action(); }
        catch (TargetInvocationException e) { if (e.GetBaseException() is IOException) return; throw; }
        throw new Exception("An unsafe deployment succeeded.");
    }

    private static void Main(string[] args)
    {
        string root = args[0], release = args[1];
        var assembly = Assembly.LoadFrom(Path.Combine(root, "native", "Nadabas.NativeUpdate.exe"));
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
        Action<string, Func<bool>> apply = (name, closed) =>
            deploy.Invoke(store, new object[] { Enum.Parse(operation, name), closed, verify, true });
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
        if (check(true, null) != "up-to-date" || feed.Requests != 1)
            throw new Exception("The bundled workbook must not offer a downgrade.");
        const string blocked = "6.02.014||||6.02.015|0";
        apply("Restore", idle);
        require(baseline);
        File.WriteAllText(state, blocked);
        apply("Install", idle);
        require(bundled);
        feed = new PilotFeed(receipt, bytes);
        if (check(true, null) != "up-to-date" || feed.Requests != 1 ||
            File.ReadAllText(state) != "6.02.016|6.02.014|||6.02.015|0")
            throw new Exception("An older block interfered with the manual check.");
        apply("Restore", idle);
        require(baseline);
        // Replay the previous signed pilot in the isolated fixture.
        File.WriteAllText(state, "6.02.014|||||0");
        File.Delete(Path.Combine(cache, "last-check"));
        feed = new PilotFeed(receipt, bytes);
        if (automatic() != "ready" || automatic() != "ready" || feed.Requests != 2)
            throw new Exception("Automatic signed update did not stage exactly once.");
        require(baseline);
        Reject(() => apply("Update", () => false));
        int checks = 0;
        Reject(() => apply("Update", () => ++checks == 1));
        require(baseline);
        string slot = Path.Combine(cache, "6.02.015", "NADABAS.xlam");
        File.WriteAllBytes(slot, altered);
        Reject(() => apply("Update", idle));
        File.WriteAllBytes(slot, bytes);
        require(baseline);
        using (File.Open(Path.Combine(cache, "state.new"), FileMode.CreateNew, FileAccess.Write, FileShare.None))
            Reject(() => apply("Update", idle));
        require(baseline);
        File.Delete(Path.Combine(cache, "state.new"));
        apply("Update", idle);
        require(bytes);
        if (automatic() != "deferred" || feed.Requests != 2) throw new Exception("Throttle failed.");
        apply("Install", idle);
        require(bundled);
        Reject(() => apply("Restore", () => false));
        apply("Restore", idle);
        require(baseline);
        if (automatic() != "paused") throw new Exception("Pause ignored.");
        stage.Invoke(store, new object[] { receipt, bytes, verify });
        apply("Update", idle);
        require(baseline);
        if (File.ReadAllText(Path.Combine(cache, "state")) != "6.02.014|||||1")
            throw new Exception("Restore did not pause updates.");
        File.WriteAllText(state, blocked);
        File.Delete(Path.Combine(cache, "last-check"));
        feed = new PilotFeed(receipt, bytes);
        if (automatic() != "blocked" || feed.Requests != 1 || check(false, "6.02.015") != "blocked")
            throw new Exception("Automatic check retried a blocked version.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, null) != "blocked" || feed.Requests != 1 || File.ReadAllText(state) != blocked)
            throw new Exception("Manual check bypassed the confirmation.");
        feed = new PilotFeed(receipt, altered);
        if (check(true, "6.02.015") == "ready" || File.ReadAllText(state) != blocked)
            throw new Exception("Damaged download cleared the block.");
        feed = new PilotFeed(receipt, bytes);
        if (check(true, "6.02.015") != "ready" || feed.Requests != 2)
            throw new Exception("Verified retry failed.");
        require(baseline);
        apply("Update", idle);
        require(bytes);
        apply("Restore", idle);
        require(baseline);
        Console.WriteLine("Verified signed staging, tamper rejection, session races, recovery, pause and explicit retry.");
    }
}
