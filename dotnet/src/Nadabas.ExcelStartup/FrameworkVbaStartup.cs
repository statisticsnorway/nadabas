using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace Nadabas.ExcelStartup;

public sealed class FrameworkVbaStartup : IExcelAddIn
{
    private const int AutomationSecurityByUi = 2;
    private const int AutomationSecurityForceDisable = 3;
    private const int AutoOpenMacro = 1;
    private const int AutoCloseMacro = 2;

    private FrameworkVbaWorkbook? payload;
    private dynamic? workbook;
    private bool initializationStarted;
    private FrameworkUpdateNotifications? updates;

    public void AutoOpen() => ExcelAsyncUtil.QueueAsMacro(Start);

    private void Start()
    {
        if (payload is not null) return;
        try
        {
            dynamic excel = ExcelDnaUtil.Application;
            RequireNoInstalledNadabas(excel.AddIns);
            string root = Path.GetDirectoryName(ExcelDnaUtil.XllPath)!;
#if NADABAS_COMPACT
            payload = FrameworkVbaWorkbook.Select(root);
#else
            payload = FrameworkVbaWorkbook.Verify(root);
#endif
            OpenWorkbook(excel, payload.Path);
            if (!(bool)workbook!.IsAddin ||
                !string.Equals((string)workbook!.FullName, payload.Path, StringComparison.OrdinalIgnoreCase))
                throw new IOException("Excel did not open the verified NADABAS add-in.");

            const string versionMacro = "'NADABAS.xlam'!InterfaceVersionUpdate.InstalledVersion";
            if (!string.Equals((string)excel.Run(versionMacro), payload.SelectedVersion, StringComparison.Ordinal))
                throw new IOException("The loaded add-in did not report the approved NADABAS version.");

#if NADABAS_EXCEL_UPDATES
            updates = new FrameworkUpdateNotifications(root);
#else
            updates = new FrameworkUpdateNotifications(() => workbook!.FollowHyperlink(FrameworkReleaseCheck.DownloadPage));
#endif
            excel.Run("'NADABAS.xlam'!InterfaceVersionUpdate.EnableManagedUpdates");
            initializationStarted = true;
            workbook!.RunAutoMacros(AutoOpenMacro);
            updates.Start();
#if NADABAS_COMPACT
            payload.Started();
#endif
        }
        catch (Exception error)
        {
            string message = error.Message;
#if NADABAS_COMPACT
            if (payload != null && payload.SelectedVersion != FrameworkVbaWorkbook.Version)
            {
                try { payload.Failed(); message += "\n\nClose and reopen Excel to use the previous working version."; }
                catch (IOException) { message += "\n\nClose Excel and choose Restore NADABAS in the Start menu."; }
            }
#endif
            try { AutoClose(); }
            catch (Exception cleanupError) { message += "\n\nClosing NADABAS failed: " + cleanupError.Message; }
            MessageBox.Show("NADABAS " + FrameworkVbaWorkbook.Version + " could not start.\n\n" + message,
                "NADABAS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void RequireNoInstalledNadabas(dynamic addIns)
    {
        try
        {
            for (var index = 1; index <= (int)addIns.Count; index++)
            {
                dynamic addIn = addIns.Item(index);
                try
                {
                    if (!(bool)addIn.Installed) continue;
                    string path = addIn.FullName;
                    string file = Path.GetFileName(path);
                    if (file.StartsWith("NADABAS", StringComparison.OrdinalIgnoreCase) &&
                        file.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase))
                        throw new IOException("A NADABAS add-in is already active: " + path);
                }
                finally { Marshal.ReleaseComObject(addIn); }
            }
        }
        finally { Marshal.ReleaseComObject(addIns); }
    }

    private void OpenWorkbook(dynamic excel, string path)
    {
        dynamic books = excel.Workbooks;
        try
        {
            if (FindOpenWorkbook(books, FrameworkVbaWorkbook.FileName) is string alreadyOpen)
                throw new IOException("A NADABAS workbook is already open: " + alreadyOpen);

            int previousSecurity = (int)excel.AutomationSecurity;
            if (previousSecurity == AutomationSecurityForceDisable)
                throw new IOException("Excel automation is configured to disable macros.");

            // Apply the user's and organization's macro policy to this programmatic open.
            try
            {
                excel.AutomationSecurity = AutomationSecurityByUi;
                workbook = books.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
            }
            finally { excel.AutomationSecurity = previousSecurity; }
        }
        finally { Marshal.ReleaseComObject(books); }
    }

    private static string? FindOpenWorkbook(dynamic books, string name)
    {
        dynamic existing;
        try { existing = books.Item(name); }
        catch (COMException error) when (error.HResult is unchecked((int)0x800A0009) or unchecked((int)0x8002000B))
        {
            // VBA subscript out of range or COM bad index. Both mean the workbook is absent.
            return null;
        }
        if (existing is null) return null;
        try { return (string)existing.FullName; }
        finally { Marshal.ReleaseComObject(existing); }
    }

    public void AutoClose()
    {
        updates?.Dispose();
        updates = null;
        try
        {
            if (workbook is null) return;
            try
            {
                if (initializationStarted) workbook.RunAutoMacros(AutoCloseMacro);
            }
            finally { workbook.Close(SaveChanges: false); }
        }
        finally
        {
            if (workbook is not null) Marshal.ReleaseComObject(workbook);
            workbook = null;
            initializationStarted = false;
            payload?.Dispose();
            payload = null;
        }
    }
}
