// Acceptance host for the installed .NET Framework compiler. Uses the build's
// actual loader and pinned helper in disposable directories without starting Excel.
using System;
using System.IO;
using System.Reflection;
using System.Threading;

internal sealed class CompactWorkbookProbe
{
    private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.NonPublic;
    private const BindingFlags Static = BindingFlags.Static | BindingFlags.NonPublic;
    private readonly Type workbook, storeType, clientType;
    private readonly string baseline;
    private readonly byte[] receipt, bytes;
    private readonly string[] keys;

    private CompactWorkbookProbe(string assembly, string baseline, string release)
    {
        var loader = Assembly.LoadFrom(Path.GetFullPath(assembly));
        workbook = loader.GetType("Nadabas.ExcelStartup.FrameworkVbaWorkbook", true);
        storeType = loader.GetType("Nadabas.PackageUpdate.WorkbookPilotStore", true);
        clientType = loader.GetType("Nadabas.ExcelStartup.FrameworkPackageClient", true);
        var bridge = loader.GetType("Nadabas.ExcelStartup.FrameworkWorkbookUpdates", true);
        keys = (string[])bridge.GetMethod("TrustedKeys", Static).Invoke(null, null);
        this.baseline = baseline;
        receipt = File.ReadAllBytes(Path.Combine(release, "workbook-v1.txt"));
        bytes = File.ReadAllBytes(Path.Combine(release, "NADABAS.xlam"));
    }

    private void Check(string root, string expected, bool confirm)
    {
        using (var selected = (IDisposable)workbook.GetMethod("Select", Static).Invoke(null, new object[] { root }))
        {
            var version = (string)workbook.GetProperty("SelectedVersion", Instance).GetValue(selected, null);
            if (version != expected) throw new IOException("Expected " + expected + ", selected " + version);
            if (confirm) workbook.GetMethod("Started", Instance).Invoke(selected, null);
            Console.WriteLine("{0}-bit host selected {1}; startup confirmed = {2}", IntPtr.Size * 8, version, confirm);
        }
    }

    private void Rehearse(string root, bool interrupt)
    {
        if (Directory.Exists(root)) throw new IOException("Use a new fixture");
        Directory.CreateDirectory(Path.Combine(root, "updater"));
        File.Copy(baseline, Path.Combine(root, "NADABAS.xlam"));
        const string helper = "Nadabas.PackageUpdate.exe";
        File.Copy(Path.Combine(Path.GetDirectoryName(baseline), helper), Path.Combine(root, "updater", helper));
        var store = storeType.GetConstructors(Instance)[0].Invoke(new object[] { root, "6.02.014", keys });
        var client = clientType.GetConstructors(Instance)[0].Invoke(new object[] { root });
        Action<string> verify = path => clientType.GetMethod("VerifyWorkbookPublisher", Instance)
            .Invoke(client, new object[] { path, CancellationToken.None });
        Action stage = () => storeType.GetMethod("Stage", Instance).Invoke(store, new object[] { receipt, bytes, verify });
        Check(root, "6.02.014", true);
        stage();
        Check(root, "6.02.015", !interrupt);
        if (!interrupt) File.WriteAllText(Path.Combine(root, "workbook-restore.request"), "");
        Check(root, "6.02.014", true);
        stage();
        Check(root, "6.02.014", true);
    }

    private static int Main(string[] args)
    {
        try
        {
            var test = new CompactWorkbookProbe(args[0], args[1], args[2]);
            test.Rehearse(args[3], false);
            test.Rehearse(args[3] + "-interrupted", true);
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
