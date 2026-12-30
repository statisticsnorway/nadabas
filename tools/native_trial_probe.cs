// Exercise the actual 6.2.16.1 and 6.02.017 pilot binaries against signed
// workbook copies. No Excel automation, live registry writes or HTTP requests.
using System;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;

[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]
internal static class NativeTrialProbe
{
    private const BindingFlags Static = BindingFlags.Static | BindingFlags.NonPublic;
    private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;
    private const string Initial = "6.02.016|6.02.014|||6.02.015|0";
    private const string Updated = "6.02.017|6.02.014|||6.02.015|0";

    private sealed class Feed : HttpMessageHandler
    {
        private readonly string directory;
        internal int Requests;
        internal Feed(string path) { directory = path; }
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            const string prefix = "https://github.com/statisticsnorway/nadabas/releases/download/compact-workbook-pilot-03/";
            var asset = ++Requests == 1 ? "workbook-v1.txt" : "NADABAS.xlam";
            if (request.RequestUri.AbsoluteUri != prefix + asset) throw new IOException("Wrong release URL.");
            return Task.FromResult(new HttpResponseMessage {
                Content = new ByteArrayContent(File.ReadAllBytes(Path.Combine(directory, asset))) });
        }
    }

    private static void Reject(Action action)
    {
        try { action(); }
        catch (TargetInvocationException e) { if (e.GetBaseException() is IOException) return; throw; }
        throw new Exception("Unexpected approval.");
    }

    private static void Main(string[] args)
    {
        var root = Path.Combine(args[0], Guid.NewGuid().ToString("N"));
        var native = Directory.CreateDirectory(Path.Combine(root, "native")).FullName;
        var addin = Directory.CreateDirectory(Path.Combine(root, "AddIn")).FullName;
        var from = Path.Combine(args[1], "bundled", "NADABAS.xlam");
        var target = Path.Combine(addin, "NADABAS.xlam");
        var old = Path.Combine(native, "Nadabas.NativeUpdate.exe");
        File.Copy(from, target);
        File.Copy(from, Path.Combine(native, "NADABAS.xlam"));
        File.Copy(Path.Combine(args[1], "Nadabas.NativeUpdate.exe"), old);
        var assembly = Assembly.LoadFrom(args[2]);
        var type = assembly.GetType("Nadabas.PackageUpdate.WorkbookPilotStore", true);
        var updates = assembly.GetType("Nadabas.ExcelStartup.FrameworkWorkbookUpdates", true);
        var keys = updates.GetMethod("TrustedKeys", Static).Invoke(null, null);
        var previous = Assembly.LoadFrom(old).GetType("Nadabas.PackageUpdate.WorkbookRelease", true);
        var receipt = File.ReadAllBytes(Path.Combine(args[3], "workbook-v1.txt"));
        Reject(() => previous.GetMethod("Read", Static).Invoke(null, new object[] { receipt, keys }));
        var trial = Path.Combine(root, "trial");
        var liveStore = Activator.CreateInstance(type, Instance, null, new object[] { root, "6.02.014", keys }, null);
        var trialStore = Activator.CreateInstance(type, Instance, null, new object[] { trial, "6.02.016", keys }, null);
        var state = Path.Combine(root, "workbook-updates", "state");
        File.WriteAllText(state, Initial);
        var verify = (Action<string>)Delegate.CreateDelegate(typeof(Action<string>),
            assembly.GetType("Nadabas.NativeUpdate.Program", true).GetMethod("VerifyPublisher", Static));
        var feed = new Feed(args[3]);
        Func<HttpMessageHandler> client = () => feed;
        Action<string, CancellationToken> publisher = (path, token) => verify(path);
        var task = (Task)updates.GetMethod("Download", Static).Invoke(null, new object[] {
            trial, "6.02.016", false, CancellationToken.None, client, publisher, null });
        task.GetAwaiter().GetResult();
        var result = task.GetType().GetProperty("Result").GetValue(task, null);
        if ((string)result.GetType().GetProperty("Status", Instance).GetValue(result, null) != "ready" || feed.Requests != 2)
            throw new Exception("Signed download not ready.");
        var apply = type.GetMethod("SwitchTrial", Instance);
        Action<object, Func<bool>> change = (source, closed) =>
            apply.Invoke(liveStore, new object[] { source, closed, verify });
        Func<bool> idle = () => true;
        Action<string, string> require = (expected, book) => {
            if (File.ReadAllText(state) != expected || !File.ReadAllBytes(target).SequenceEqual(File.ReadAllBytes(book)))
                throw new Exception("Unexpected state or workbook.");
        };
        Reject(() => change(trialStore, () => false));
        int n = 0;
        Reject(() => change(trialStore, () => ++n == 1));
        var slot = Path.Combine(trial, "workbook-updates", "6.02.017", "NADABAS.xlam");
        var update = Path.Combine(args[3], "NADABAS.xlam");
        var damaged = File.ReadAllBytes(slot);
        damaged[7] ^= 1;
        File.WriteAllBytes(slot, damaged);
        Reject(() => change(trialStore, idle));
        File.WriteAllBytes(slot, File.ReadAllBytes(update));
        using (File.Open(state + ".new", FileMode.CreateNew, FileAccess.Write, FileShare.None))
            Reject(() => change(trialStore, idle));
        File.Delete(state + ".new");
        require(Initial, from);
        change(trialStore, idle);
        require(Updated, update);
        Reject(() => change(trialStore, idle));
        Reject(() => change(null, () => false));
        change(null, idle);
        require(Initial, from);
        Console.WriteLine("Passed: old pin rejected 017, exact GitHub paths, signed staging, open/racing Excel, tamper, failed state commit, 016 -> 017 -> 016.");
    }
}
