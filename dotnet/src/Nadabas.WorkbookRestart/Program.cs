using System.Diagnostics;
using System.Globalization;
using System.Windows.Forms;

namespace Nadabas.WorkbookRestart;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
#if NADABAS_PILOT_REPAIR
            if (args.Length == 3 && args[0] == "verify-approved-workbook")
            {
                using var lease = File.OpenRead(args[2]);
                Nadabas.PackageUpdate.WorkbookPilotApproval.VerifyFile(lease);
                Console.WriteLine("pilot-workbook-approved");
                return 0;
            }
#endif
            if (args.Length == 3 && args[0] == "verify-workbook")
            {
                using var lease = File.OpenRead(args[2]);
                Nadabas.PackageUpdate.PublisherTrust.Verify(args[2]);
                Console.WriteLine("publisher-verified");
                return 0;
            }
            if (args.Length == 1 && args[0] == "restore")
            {
                if (ExcelOpen()) throw new IOException("Save your work and close every Excel window before restoring NADABAS.");
                var root = Directory.GetParent(AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar))!.FullName;
                var marker = Path.Combine(root, "workbook-restore.request");
                if (!File.Exists(marker))
                    using (File.Open(marker, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { }
                MessageBox.Show("Open Excel to use the previous working version of NADABAS. Pilot updates will be paused.", "NADABAS");
                return 0;
            }
            if (args.Length != 4 || args[0] != "prepare-excel-restart") return 2;
            using var excel = Process.GetProcessById(int.Parse(args[2], CultureInfo.InvariantCulture));
            if (!excel.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase) ||
                excel.StartTime.ToUniversalTime().Ticks != long.Parse(args[3], CultureInfo.InvariantCulture)) return 2;
            var path = excel.MainModule!.FileName;
            if (!Path.GetFileName(path).Equals("EXCEL.EXE", StringComparison.OrdinalIgnoreCase)) return 2;
            Console.WriteLine("restart-helper-ready");
            Console.Out.Flush();
            if (excel.WaitForExit(60000) && !ExcelOpen()) Process.Start(new ProcessStartInfo(path, "/x") { UseShellExecute = false });
            return 0;
        }
        catch (Exception e)
        {
            if (args.Length == 1 && args[0] == "restore") MessageBox.Show(e.Message, "Restore NADABAS");
            return 1;
        }
    }

    private static bool ExcelOpen()
    {
        var sessions = Process.GetProcessesByName("EXCEL");
        try { return sessions.Length != 0; }
        finally { foreach (var session in sessions) session.Dispose(); }
    }
}
