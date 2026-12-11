using System.Net.Http;
using System.Windows.Forms;
using ExcelDna.Integration;
using Microsoft.Win32;

namespace Nadabas.ExcelStartup;

public static class FrameworkUpdateCommand
{
    internal static FrameworkUpdateNotifications? Current { get; set; }

    [ExcelCommand(Name = "NADABAS.CheckUpdates", Description = "Check for a newer NADABAS workbook")]
    public static void CheckUpdates() => Current?.Check(manual: true);
}

internal sealed class FrameworkUpdateNotifications : IDisposable
{
    private const string Settings = @"HKEY_CURRENT_USER\Software\VB and VBA Program Settings\NADABAS\";
    private const string Updates = Settings + "VersionUpdate";
    private readonly HttpClient client = new(FrameworkReleaseCheck.CreateHandler(System.Net.ServicePointManager.SecurityProtocol))
    {
        Timeout = TimeSpan.FromSeconds(15),
        MaxResponseContentBufferSize = 1024 * 1024
    };
    private readonly CancellationTokenSource lifetime = new();
    private readonly System.Windows.Forms.Timer timer = new() { Interval = 60000 };
    private readonly Action openDownloadPage;
    private Form? notice;
    private Label? message;
    private LinkLabel? link;
    private bool checking, manualRequested, disposed;
    private DateTime lastAttempt;

    internal FrameworkUpdateNotifications(Action openDownloadPage)
    {
        this.openDownloadPage = openDownloadPage;
        timer.Tick += (_, _) => Check(manual: false);
    }

    internal void Start()
    {
        FrameworkUpdateCommand.Current = this;
        timer.Start();
    }

    private static string Setting(string path, string name, string fallback)
        => Registry.GetValue(path, name, fallback)?.ToString() ?? fallback;

    private static bool SettingsError(Exception e) => e is IOException or UnauthorizedAccessException or System.Security.SecurityException;

    private static bool Enabled() => Setting(Updates, "ChecksEnabled", "1") != "0";

    internal void Check(bool manual)
    {
        if (disposed) return;
        if (!manual)
        {
            if (checking || (DateTime.Today - lastAttempt).TotalDays < 7) return;
            try
            {
                if (!Enabled()) return;
                if (int.TryParse(Setting(Updates, "LastCheckDay", "0"), out int day) && DateTime.Today.ToOADate() - day < 7) return;
            }
            catch (Exception e) when (SettingsError(e)) { return; }
        }
        else
        {
            manualRequested = true;
            Display(Text("checking"), false);
        }
        if (checking) return;
        checking = true;
        lastAttempt = DateTime.Today;
        try { Registry.SetValue(Updates, "LastCheckDay", ((int)lastAttempt.ToOADate()).ToString()); }
        catch (Exception e) when (SettingsError(e)) { }
        _ = FetchAndNotify(lifetime.Token);
    }

    private async Task FetchAndNotify(CancellationToken token)
    {
        try
        {
            // Even proxy discovery and TLS setup must start away from Excel's UI thread.
            var result = await Task.Run(() => FrameworkReleaseCheck.FetchAsync(client, token), token).ConfigureAwait(false);
            if (!token.IsCancellationRequested)
                ExcelAsyncUtil.QueueAsMacro(() => Complete(result));
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        catch (ObjectDisposedException) when (token.IsCancellationRequested) { }
    }

    private void Complete(FrameworkReleaseCheck result)
    {
        if (disposed) return;
        checking = false;
        bool manual = manualRequested;
        manualRequested = false;
        try
        {
            if (result.VersionText != null) Registry.SetValue(Updates, "LatestVersion", result.VersionText);
            if (!manual && !Enabled()) return;
        }
        catch (Exception e) when (SettingsError(e)) { if (!manual) return; }
        if (manual ? notice == null : !result.IsNewer) return;
        if (result.Error != null)
        {
            string key = result.Error is "JSON" or "tag_name" ? "format" : "unavailable";
            Display(Text(key) + " (" + result.Error + ")", false);
        }
        else
        {
            string status = Text(result.IsNewer ? "newer" : "current");
            Display(status + "\n\n" + string.Format(Text("versions"), FrameworkVbaWorkbook.Version, result.VersionText), result.IsNewer);
        }
    }

    private void Display(string body, bool available)
    {
        if (notice == null)
        {
            notice = new Form { Text = "NADABAS", StartPosition = FormStartPosition.CenterScreen, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false };
            var panel = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Padding = new Padding(16) };
            message = new Label { AutoSize = true, MaximumSize = new System.Drawing.Size(380, 0) };
            link = new LinkLabel { AutoSize = true, Text = Text("download") };
            link.LinkClicked += (_, _) => ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (!disposed) openDownloadPage();
            });
            var close = new Button { Text = "OK", AutoSize = true };
            close.Click += (_, _) => notice?.Close();
            notice.CancelButton = close;
            panel.Controls.Add(message);
            panel.Controls.Add(link);
            panel.Controls.Add(close);
            notice.Controls.Add(panel);
            notice.FormClosed += (_, _) => notice = null;
        }
        message!.Text = body;
        link!.Visible = available;
        if (!notice.Visible) notice.Show();
    }

    private static string Text(string key)
    {
        string code;
        try { code = Setting(Settings + "Language", "Code", "3"); }
        catch (Exception e) when (SettingsError(e)) { code = "3"; }
        int index = code switch { "4" => 1, "5" => 2, "6" => 3, _ => 0 };
        return key switch
        {
            "checking" => new[] { "Checking GitHub. You can keep working in Excel.", "Vérification sur GitHub. Vous pouvez continuer à utiliser Excel.", "A verificar no GitHub. Pode continuar a trabalhar no Excel.", "Memeriksa GitHub. Anda dapat terus menggunakan Excel." }[index],
            "format" => new[] { "GitHub replied, but the published version could not be read.", "GitHub a répondu, mais la version publiée est illisible.", "O GitHub respondeu, mas não foi possível ler a versão publicada.", "GitHub merespons, tetapi versi yang diterbitkan tidak dapat dibaca." }[index],
            "unavailable" => new[] { "Could not retrieve the release from GitHub. Try again later.", "Impossible de récupérer la version sur GitHub. Réessayez plus tard.", "Não foi possível obter a versão no GitHub. Tente novamente mais tarde.", "Rilis tidak dapat diambil dari GitHub. Coba lagi nanti." }[index],
            "current" => new[] { "No newer NADABAS version is published.", "Aucune version plus récente de NADABAS n’est publiée.", "Não existe uma versão mais recente do NADABAS publicada.", "Belum ada versi NADABAS yang lebih baru." }[index],
            "newer" => new[] { "A newer NADABAS version is available.", "Une nouvelle version de NADABAS est disponible.", "Está disponível uma nova versão do NADABAS.", "Versi NADABAS yang lebih baru tersedia." }[index],
            "versions" => new[] { "Installed: {0}\nPublished: {1}", "Version installée : {0}\nVersion publiée : {1}", "Versão instalada: {0}\nVersão publicada: {1}", "Versi terpasang: {0}\nVersi yang diterbitkan: {1}" }[index],
            "download" => new[] { "Open the NADABAS download page", "Ouvrir la page de téléchargement NADABAS", "Abrir a página de transferências do NADABAS", "Buka halaman unduhan NADABAS" }[index],
            _ => throw new ArgumentOutOfRangeException(nameof(key))
        };
    }

    public void Dispose()
    {
        disposed = true;
        FrameworkUpdateCommand.Current = null;
        timer.Dispose();
        lifetime.Cancel();
        client.Dispose();
        lifetime.Dispose();
        notice?.Close();
    }
}
