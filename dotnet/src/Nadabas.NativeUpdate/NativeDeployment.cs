namespace Nadabas.PackageUpdate;

// Excel always opens the same ordinary XLAM. The baseline and verified slots
// remain independent of this copy, including after interrupted replacements.
internal sealed partial class WorkbookPilotStore
{
#if NADABAS_DISCOVERY
    internal const string NativeBaseline = "6.02.018";
    internal const string BaselineDigest = "6F74863A94D30CF1AFDB843D978C40A0AF245383F783AD16039FFF533B9F3A65";
    internal const string BundledVersion = "6.02.019";
    internal const string BundledDigest = "758453C63384C9849115DC08652AB6738EA7EB11D9FFB39E59A0D0CB3AAA2575";
#else
    internal const string NativeBaseline = "6.02.014";
    internal const string BaselineDigest = "ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08";
    internal const string BundledVersion = "6.02.016";
    internal const string BundledDigest = "404F970BA7DD61E674AE1CA9D0FD1C823EF3A78AE8EBF1A4154F4005C6EF2139";
#endif
    private const string Legacy014 = "ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08";
    private const string Legacy016 = "404F970BA7DD61E674AE1CA9D0FD1C823EF3A78AE8EBF1A4154F4005C6EF2139";
    private const string PreviousPilotDigest = "B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F";

    internal static bool IsApprovedWorkbook(string digest) =>
        digest == BaselineDigest || digest == BundledDigest || digest == PreviousPilotDigest ||
        digest == WorkbookPilotApproval.Hash || digest == Legacy014 || digest == Legacy016;

#if NADABAS_DISCOVERY
    private static bool Eligible(WorkbookRelease release) =>
        release.Channel == WorkbookRelease.Track.Stable ||
        (release.Channel == WorkbookRelease.Track.Preview && UpdatePolicy.Read().IncludePreview);

    private static void RequireChannel(WorkbookRelease release)
    {
        if (!Eligible(release)) throw new IOException("The update channel is no longer allowed.");
    }

    // Ignore pending offers from a previous channel, including the old pilot.
    // Keep the signed files available to verify installed and recovery versions.
    internal void RefreshPending()
    {
        using var gate = Gate();
        var state = Read();
        if (state.Pending == "" || state.Paused || state.Trial != "") return;
        using var book = VerifySlot(state.Pending, out var release);
        if (Eligible(release)) return;
        state.Pending = "";
        Write(state);
    }

    internal void Resume(string expectedActive, Action<string> verifyPublisher)
    {
        using var gate = Gate();
        var state = Read(requireValid: true);
        if (!state.Paused || state.Active != expectedActive || state.Pending != "" || state.Trial != "")
            throw new IOException("Recovery state changed.");
        UpdatePolicy.Read().RequireAllowed(true);
        RequireInstalled(Plain(Path.Combine(root, "AddIn", "NADABAS.xlam")), state, verifyPublisher);
        state.Paused = false;
        Write(state);
    }

    private static void VerifyCatalogFor(string folder, FileStream proof, WorkbookRelease release)
    {
        if (release.Version == WorkbookPilotApproval.Version)
            WorkbookPilotApproval.RequireRelease(release.Version, release.Hash);
        else
            PublisherTrust.VerifyCatalog(Path.Combine(folder, PilotChannel.Catalog), proof);
    }

    // Without an Office SIP, require the independently publisher-signed receipt
    // and a matching Ed25519 signature over the opened workbook.
    internal static void VerifyPublishedCopy(string path, byte[] bytes, string[] trustedKeys)
    {
        var folder = Path.GetDirectoryName(path)!;
        using var proof = File.OpenRead(Plain(Path.Combine(folder, WorkbookRelease.Receipt)));
        var release = WorkbookRelease.Read(Bytes(proof, 1024), trustedKeys);
        VerifyCatalogFor(folder, proof, release);
        release.Verify(bytes);
    }
#endif

    private void RequireInstalled(string target, State state, Action<string> verifyPublisher)
    {
        using var current = File.OpenRead(target);
        var digest = WorkbookRelease.Digest(Bytes(current, WorkbookRelease.MaxBytes));
        if ((state.Active == WorkbookPilotApproval.Version && digest == WorkbookPilotApproval.Hash) ||
            (state.Active == BundledVersion && digest == BundledDigest) ||
            (state.Active == NativeBaseline && digest == BaselineDigest))
        {
            verifyPublisher(target);
            return;
        }
        using var slot = VerifySlot(state.Active, out var release);
        if (release.Hash != digest) throw new IOException("The installed workbook differs from its signed release.");
        verifyPublisher(slot.Name);
    }

    internal void VerifyInstalled(Action<string> verifyPublisher)
    {
        using var gate = Gate();
        RequireInstalled(Plain(Path.Combine(root, "AddIn", "NADABAS.xlam")), Read(), verifyPublisher);
    }

    // Own the entire check, offer and wait, without holding the journal lock
    // while the user makes a decision or finishes working in Excel.
    internal FileStream? TryBeginCheck()
    {
        var path = Plain(Path.Combine(Cache, "offer.lock"));
        try { return File.Open(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
        catch (IOException error) when ((error.HResult & 0xffff) is 32 or 33) { return null; }
    }

    private string SkipPath(string version) =>
        Plain(Path.Combine(Cache, "skip-" + WorkbookRelease.RequireVersion(version)));

    internal bool Skipped(string version) => File.Exists(SkipPath(version));

    internal void Skip(string version)
    {
        using var gate = Gate();
        var state = Read();
        if (state.Pending != version) return;
        using var marker = File.Open(SkipPath(version), FileMode.OpenOrCreate, FileAccess.Write, FileShare.None);
        state.Pending = "";
        Write(state);
    }

    internal bool VerifyOffer(string version, Action<string> verifyPublisher)
    {
        using var gate = Gate();
        var state = Read();
        if (state.Paused || state.Pending != version || state.Blocked == version || state.Trial != "" ||
            Version.Parse(version) <= Version.Parse(state.Active))
            throw new IOException("The pending update changed.");
        using var file = VerifySlot(version, out var offer, requireChannel: true);
        verifyPublisher(file.Name);
        return offer.Channel == WorkbookRelease.Track.Preview;
    }

    internal enum Operation { Install, Update, Restore }

    internal string Deploy(Operation operation, Func<bool> excelClosed, Action<string> verifyPublisher,
        bool manual = false, string? acceptedVersion = null)
    {
        using var gate = Gate();
        var state = Read();
        if (!excelClosed()) throw new IOException("Close Excel first.");
        if (operation == Operation.Update && (state.Paused || state.Pending == "" ||
            state.Pending == state.Blocked || state.Trial != "" || state.Pending != acceptedVersion))
            throw new IOException("The accepted update is no longer pending.");

        var folder = Plain(Path.Combine(root, "AddIn"));
        Directory.CreateDirectory(folder);
        var target = Plain(Path.Combine(folder, "NADABAS.xlam"));
        // A repair must never downgrade a newer workbook or trust the journal alone.
        var newer = Version.Parse(state.Active) > Version.Parse(BundledVersion);
        if (operation == Operation.Install && newer)
        {
            RequireInstalled(target, state, verifyPublisher);
            return state.Active;
        }

        var version = operation switch
        {
            Operation.Update => state.Pending,
            Operation.Restore when newer => RecoveryVersion(state),
            Operation.Restore => baseline,
            Operation.Install => BundledVersion,
            _ => throw new ArgumentOutOfRangeException(nameof(operation))
        };
        if (operation == Operation.Update)
        {
            UpdatePolicy.Read().RequireAllowed(manual, version);
            if (Version.Parse(version) <= Version.Parse(state.Active)) throw new IOException("Invalid update order.");
        }

        using var source = operation switch
        {
            _ when version == BundledVersion => File.OpenRead(Plain(Path.Combine(root, "native", "NADABAS.xlam"))),
            _ when version == baseline => File.OpenRead(Plain(Path.Combine(root, "NADABAS.xlam"))),
            _ => VerifySlot(version, out _, requireChannel: true)
        };
        source.Position = 0;
        var bytes = Bytes(source, WorkbookRelease.MaxBytes);
        var digest = WorkbookRelease.Digest(bytes);
        if (version == BundledVersion && digest != BundledDigest) throw new IOException("Unexpected bundled workbook.");
        if (version == baseline && digest != BaselineDigest) throw new IOException("Unexpected baseline.");
        verifyPublisher(source.Name);

        if (File.Exists(target))
        {
            using var current = File.OpenRead(target);
            var previous = WorkbookRelease.Digest(Bytes(current, WorkbookRelease.MaxBytes));
            if (!IsApprovedWorkbook(previous)) RequireInstalled(target, state, verifyPublisher);
        }

        if (operation == Operation.Install)
        {
            // Published releases and their cache are independent of this bundled copy.
            if (state.Trial != "") state.Blocked = state.Trial;
            if (state.Active != version) state.Previous = state.Active;
        }
        else
        {
            state.Previous = operation == Operation.Update ? state.Active : "";
            state.Paused = operation == Operation.Restore;
        }
        state.Active = version;
        state.Trial = state.Pending = "";
        ReplaceAndCommit(target, bytes, state, excelClosed);
        return version;
    }

    private string RecoveryVersion(State state)
    {
        if (state.Previous == "" || Version.Parse(state.Previous) <= Version.Parse(BundledVersion) ||
            Version.Parse(state.Previous) >= Version.Parse(state.Active)) return BundledVersion;
        try
        {
            using var previous = VerifySlot(state.Previous, out _, requireChannel: true);
            return state.Previous;
        }
        catch (IOException) { return BundledVersion; }
    }

    private void ReplaceAndCommit(string target, byte[] bytes, State state, Func<bool> excelClosed)
    {
        var temporary = Plain(target + "." + Guid.NewGuid().ToString("N") + ".tmp");
        var backup = Plain(temporary + ".bak");
        try
        {
            using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                output.Write(bytes, 0, bytes.Length);
                output.Flush(true);
            }
            if (!excelClosed()) throw new IOException("Excel opened during update.");
            var existing = File.Exists(target);
            if (existing) File.Replace(temporary, target, backup);
            else File.Move(temporary, target);
            try { Write(state); }
            catch
            {
                if (existing) File.Replace(backup, target, null);
                else File.Delete(target);
                throw;
            }
            if (existing) File.Delete(backup);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }
}
