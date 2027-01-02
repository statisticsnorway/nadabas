namespace Nadabas.PackageUpdate;

// The installer owns the baseline. Releases live in independent immutable slots.
internal sealed partial class WorkbookPilotStore
{
    private readonly string root, baseline;
    internal string Cache { get; }
    private readonly string[] keys;

    internal WorkbookPilotStore(string install, string baseline, string[] keys)
    {
        root = Path.GetFullPath(install);
        this.baseline = WorkbookRelease.RequireVersion(baseline);
        this.keys = keys;
        Cache = Plain(Path.Combine(root, "workbook-updates"));
        Directory.CreateDirectory(Cache);
    }

    internal static string Plain(string path)
    {
        for (var p = Path.GetFullPath(path); p != null; p = Path.GetDirectoryName(p))
        {
            try
            {
                if ((File.GetAttributes(p) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Linked workbook-update paths are not supported.");
            }
            catch (FileNotFoundException) { }
            catch (DirectoryNotFoundException) { }
        }
        return path;
    }

    private FileStream Gate()
    {
        var path = Plain(Path.Combine(Cache, "store.lock"));
        for (int attempt = 0; ; attempt++)
        {
            try { return new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException e) when (attempt < 20 && (e.HResult & 0xffff) is 32 or 33) { Thread.Sleep(20); }
        }
    }
    private string Slot(string version) => Plain(Path.Combine(Cache, WorkbookRelease.RequireVersion(version)));
    private string StatePath => Plain(Path.Combine(Cache, "state"));
    // The XLL records successful startup. Direct Excel registration records
    // the installed bytes and cannot attest that Excel executed Auto_Open.
    private sealed class State
    {
        internal string Active = "", Previous = "", Pending = "", Trial = "", Blocked = "";
        internal bool Paused;
    }

    private State Read(bool requireValid = false)
    {
        if (!File.Exists(StatePath)) return new State { Active = baseline };
        if (new FileInfo(StatePath).Length <= 256)
        {
            var f = File.ReadAllText(StatePath).Split('|');
            if (f.Length == 6 && f[0] != "" && (f[5] == "0" || f[5] == "1"))
            {
                try
                {
                    foreach (var v in f.Take(5).Where(v => v != "")) WorkbookRelease.RequireVersion(v);
                    return new State { Active = f[0], Previous = f[1], Pending = f[2], Trial = f[3], Blocked = f[4], Paused = f[5] == "1" };
                }
                catch (IOException) { }
            }
        }
        if (requireValid) throw new IOException("Invalid update journal. Repair the installation.");
        return new State { Active = baseline, Paused = true };
    }

    private void Write(State s)
    {
        var path = Plain(Path.Combine(Cache, "state.new"));
        using (var output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
        {
            var bytes = System.Text.Encoding.ASCII.GetBytes(string.Join("|", s.Active, s.Previous, s.Pending, s.Trial, s.Blocked, s.Paused ? "1" : "0"));
            output.Write(bytes, 0, bytes.Length);
            output.Flush(true);
        }
        var destination = StatePath;
        if (!File.Exists(destination)) { File.Move(path, destination); return; }
        // Hold the journal gate. Only retry a transient Windows replacement
        // failure while both the original and the flushed staging file exist.
        for (int attempt = 0; ; attempt++)
        {
            try { File.Replace(path, destination, null); return; }
            catch (IOException e) when (attempt < 5 && (e.HResult & 0xffff) is 32 or 33 or 1175 &&
                File.Exists(Plain(path)) && File.Exists(Plain(destination)))
            {
                Thread.Sleep(40 * (attempt + 1));
            }
        }
    }

    internal (string active, string pending, string blocked, bool paused) Status()
    {
        using var gate = Gate();
        var s = Read();
        return (s.Active, s.Pending, s.Blocked, s.Paused);
    }

    internal static byte[] Bytes(FileStream file, int max)
    {
        if (file.Length > max) throw new IOException("Workbook update file exceeds size limit.");
        using var memory = new MemoryStream();
        file.CopyTo(memory);
        return memory.ToArray();
    }

    internal void Stage(byte[] receipt, byte[] bytes, Action<string> verifyPublisher) =>
        StageChecked(receipt, bytes, verifyPublisher, null);

    internal void StageChecked(byte[] receipt, byte[] bytes, Action<string> verifyPublisher, string? retryVersion,
        byte[]? catalog = null)
    {
        var release = WorkbookRelease.Read(receipt, keys);
        release.Verify(bytes);
        var temporary = Plain(Path.Combine(Cache, Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(temporary);
        var book = Plain(Path.Combine(temporary, "NADABAS.xlam"));
        var record = Plain(Path.Combine(temporary, WorkbookRelease.Receipt));
        try
        {
            File.WriteAllBytes(book, bytes);
            File.WriteAllBytes(record, receipt);
#if NADABAS_DISCOVERY
            if (catalog != null)
                File.WriteAllBytes(Plain(Path.Combine(temporary, PilotChannel.Catalog)), catalog);
            RequireChannel(release);
            using (var proof = File.OpenRead(record)) VerifyCatalogFor(temporary, proof, release);
#endif
            using (var lease = File.OpenRead(book)) verifyPublisher(book);
            using var gate = Gate();
            var s = Read();
            if (s.Paused || s.Trial != "" ||
                Version.Parse(release.Version) <= Version.Parse(s.Pending == "" ? s.Active : s.Pending)) return;
            if (retryVersion != null)
            {
                if (s.Pending != "" || s.Blocked != retryVersion || release.Version != retryVersion)
                    throw new IOException("The blocked update changed.");
            }
            else if (s.Blocked == release.Version) return;
            var slot = Slot(release.Version);
            if (!Directory.Exists(slot)) Directory.Move(temporary, slot);
            // Reuse an orphan from an interrupted stage only after re-verifying its bytes.
            using var existing = VerifySlot(release.Version, out var verified);
            if (verified.Hash != release.Hash || verified.Channel != release.Channel)
                throw new IOException("Published workbook version changed.");
            // Commit consent and the verified replacement together, never unblock on failure.
            if (retryVersion != null) s.Blocked = "";
            s.Pending = release.Version;
            Write(s);
        }
        finally
        {
            if (Directory.Exists(Plain(temporary)))
            {
                File.Delete(Plain(book));
                File.Delete(Plain(record));
#if NADABAS_DISCOVERY
                File.Delete(Plain(Path.Combine(temporary, PilotChannel.Catalog)));
#endif
                Directory.Delete(temporary);
            }
        }
    }

    internal FileStream VerifySlot(string version, out WorkbookRelease verified, bool requireChannel = false)
    {
        var dir = Slot(version);
        using var receipt = File.OpenRead(Plain(Path.Combine(dir, WorkbookRelease.Receipt)));
        verified = WorkbookRelease.Read(Bytes(receipt, 1024), keys);
        if (verified.Version != version) throw new IOException("Workbook slot version mismatch.");
#if NADABAS_DISCOVERY
        VerifyCatalogFor(dir, receipt, verified);
        if (requireChannel) RequireChannel(verified);
#endif
        var lease = File.OpenRead(Plain(Path.Combine(dir, "NADABAS.xlam")));
        try { verified.Verify(Bytes(lease, WorkbookRelease.MaxBytes)); return lease; }
        catch { lease.Dispose(); throw; }
    }

    internal (string version, FileStream session) Begin(Func<string, bool> allowed)
    {
        using var gate = Gate();
        var s = Read();
        var path = Plain(Path.Combine(Cache, "sessions"));
        bool alone;
        try { using var probe = new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); alone = true; }
        catch (IOException e) when ((e.HResult & 0xffff) is 32 or 33) { alone = false; }
        if (s.Trial != "")
        {
            if (!alone) throw new IOException("Another Excel session is testing the workbook update. Wait for it to finish.");
            s.Blocked = s.Trial;
            s.Trial = "";
            Write(s);
        }
        if (alone && !s.Paused && s.Pending != "" && allowed(s.Pending))
        {
            s.Trial = s.Pending;
            s.Pending = "";
            Write(s);
        }
        return (s.Trial != "" ? s.Trial : s.Active, File.OpenRead(path));
    }

    internal void Started(string version)
    {
        using var gate = Gate();
        var s = Read();
        if (s.Trial != version) return;
        s.Previous = s.Active;
        s.Active = version;
        s.Trial = "";
        Write(s);
    }

    internal void Failed(string version)
    {
        using var gate = Gate();
        var s = Read();
        if (version == baseline || (s.Active != version && s.Trial != version)) return;
        if (s.Active == version) { s.Active = s.Previous == "" ? baseline : s.Previous; s.Previous = ""; }
        s.Blocked = version;
        s.Pending = s.Trial = "";
        Write(s);
    }

    internal void Restore()
    {
        using var gate = Gate();
        using var closed = new FileStream(Plain(Path.Combine(Cache, "sessions")), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        var s = Read();
        if (!s.Paused && s.Trial == "" && s.Pending == "") s.Active = s.Previous == "" ? baseline : s.Previous;
        s.Previous = s.Pending = s.Trial = "";
        s.Paused = true;
        Write(s);
    }
}
