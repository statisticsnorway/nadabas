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
#if NADABAS_EXCEL_UPDATES
    private readonly FrameworkPackageClient packages;
    private bool restarting;
#else
    private readonly Action openDownloadPage;
#endif
    private Form? notice;
    private Label? message;
    private LinkLabel? link;
    private bool checking, manualRequested, disposed;
    private DateTime lastAttempt;

#if NADABAS_EXCEL_UPDATES
    internal FrameworkUpdateNotifications(string root)
    {
        packages = new FrameworkPackageClient(root);
#else
    internal FrameworkUpdateNotifications(Action openDownloadPage)
    {
        this.openDownloadPage = openDownloadPage;
#endif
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
#if NADABAS_EXCEL_UPDATES
            if (checking || DateTime.UtcNow - lastAttempt < TimeSpan.FromHours(6)) return;
            try { if (!Enabled()) return; }
            catch (Exception e) when (SettingsError(e)) { return; }
#else
            if (checking || (DateTime.Today - lastAttempt).TotalDays < 7) return;
            try
            {
                if (!Enabled()) return;
                if (int.TryParse(Setting(Updates, "LastCheckDay", "0"), out int day) && DateTime.Today.ToOADate() - day < 7) return;
            }
            catch (Exception e) when (SettingsError(e)) { return; }
#endif
        }
        else
        {
            manualRequested = true;
            Display(Text("checking"), false);
        }
        if (checking) return;
        checking = true;
#if NADABAS_EXCEL_UPDATES
        lastAttempt = DateTime.UtcNow;
        _ = CheckPackage(manual, lifetime.Token);
#else
        lastAttempt = DateTime.Today;
        try { Registry.SetValue(Updates, "LastCheckDay", ((int)lastAttempt.ToOADate()).ToString()); }
        catch (Exception e) when (SettingsError(e)) { }
        _ = FetchAndNotify(lifetime.Token);
#endif
    }

#if NADABAS_EXCEL_UPDATES
    private async Task CheckPackage(bool manual, CancellationToken token)
    {
        FrameworkDownloadStatus result;
        try { result = await Task.Run(() => packages.Check(manual, token), token).ConfigureAwait(false); }
        catch (Exception) when (token.IsCancellationRequested) { return; }
        catch (Exception) { result = new FrameworkDownloadStatus { Status = "failed" }; }
        if (token.IsCancellationRequested) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            checking = false;
            bool requested = manualRequested;
            manualRequested = false;
            if (disposed || (!requested && result.Status != "ready") || (requested && notice == null)) return;
            bool ready = result.Status == "ready";
            string key = ready ? "ready" : result.Status switch
            {
                "paused" => "paused", "blocked" => "blocked", "up-to-date" => "current", "disabled" => "disabled", "checking" => "checking", _ => "unavailable"
            };
            Display(Text(key) + (ready && result.Version != null ? " (" + result.Version + ")" : ""), ready);
        });
    }

    private async void Restart()
    {
        if (disposed || restarting) return;
        restarting = true;
        try
        {
            if (!packages.CanRestart()) { restarting = false; Display(Text("saveFirst"), true); return; }
            await Task.Run(() => packages.PrepareRestart(lifetime.Token)).ConfigureAwait(false);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                restarting = false;
                if (disposed) return;
                if (!packages.CanRestart()) { Display(Text("saveFirst"), true); return; }
                dynamic excel = ExcelDnaUtil.Application;
                excel.DisplayAlerts = true;
                excel.Quit();
            });
        }
        catch (Exception)
        {
            if (!disposed) ExcelAsyncUtil.QueueAsMacro(() => { restarting = false; if (!disposed) Display(Text("restartFailed"), true); });
        }
    }
#else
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

#endif

    private void Display(string body, bool available)
    {
        if (notice == null)
        {
            notice = new Form { Text = "NADABAS", StartPosition = FormStartPosition.CenterScreen, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false };
            var panel = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Padding = new Padding(16) };
            message = new Label { AutoSize = true, MaximumSize = new System.Drawing.Size(380, 0) };
#if NADABAS_EXCEL_UPDATES
            link = new LinkLabel { AutoSize = true, Text = Text("restart") };
            link.LinkClicked += (_, _) => ExcelAsyncUtil.QueueAsMacro(Restart);
#else
            link = new LinkLabel { AutoSize = true, Text = Text("download") };
            link.LinkClicked += (_, _) => ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (!disposed) openDownloadPage();
            });
#endif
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
            "paused" => new[] { "Pilot updates are paused after recovery.", "Les mises � jour pilotes sont suspendues apr�s la restauration.", "As atualiza��es piloto est�o pausadas ap�s a recupera��o.", "Pembaruan pilot dijeda setelah pemulihan." }[index],
            "blocked" => new[] { "The previous version was retained after an unsuccessful update.", "La version pr�c�dente a �t� conserv�e apr�s un �chec de mise � jour.", "A vers�o anterior foi mantida ap�s uma falha na atualiza��o.", "Versi sebelumnya dipertahankan setelah pembaruan gagal." }[index],
            "ready" => new[] { "The signed update is ready.", "La mise à jour signée est prête.", "A atualização assinada está pronta.", "Pembaruan bertanda tangan siap." }[index],
            "restart" => new[] { "Restart Excel and update NADABAS", "Redémarrer Excel et mettre à jour NADABAS", "Reiniciar o Excel e atualizar o NADABAS", "Mulai ulang Excel dan perbarui NADABAS" }[index],
            "saveFirst" => new[] { "Save your work and close other Excel sessions, then select restart.", "Enregistrez votre travail et fermez les autres sessions Excel avant de redémarrer.", "Salve seu trabalho e feche as outras sessões do Excel antes de reiniciar.", "Simpan pekerjaan dan tutup sesi Excel lain sebelum memulai ulang." }[index],
            "restartFailed" => new[] { "Could not prepare the restart. Check the update again.", "Impossible de préparer le redémarrage. Vérifiez à nouveau la mise à jour.", "Não foi possível preparar o reinício. Verifique a atualização novamente.", "Gagal menyiapkan mulai ulang. Periksa pembaruan lagi." }[index],
            "disabled" => new[] { "Updates are disabled by policy.", "Les mises à jour sont désactivées par la stratégie.", "As atualizações estão desativadas por política.", "Pembaruan dinonaktifkan oleh kebijakan." }[index],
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
