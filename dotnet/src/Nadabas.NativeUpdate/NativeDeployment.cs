namespace Nadabas.PackageUpdate;

// Excel always opens the same ordinary XLAM. The baseline and verified slots
// remain independent of this copy, including after interrupted replacements.
internal sealed partial class WorkbookPilotStore
{
    internal const string NativeBaseline = "6.02.014";
    internal const string BaselineDigest = "ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08";

    internal enum Operation { Install, Update, Restore }

    internal string Deploy(Operation operation, Func<bool> excelClosed, Action<string> verifyPublisher,
        bool manual = false)
    {
        using var gate = Gate();
        var state = Read();
        if (!excelClosed()) throw new IOException("Close Excel first.");
        if (operation == Operation.Update && (state.Paused || state.Pending == "" ||
            state.Pending == state.Blocked || state.Trial != "")) return state.Active;

        var version = operation switch
        {
            Operation.Update => state.Pending,
            Operation.Restore => baseline,
            _ => state.Active
        };
        if (operation == Operation.Update)
        {
            UpdatePolicy.Read().RequireAllowed(manual, version);
            if (Version.Parse(version) <= Version.Parse(state.Active)) throw new IOException("Invalid update order.");
        }

        var folder = Plain(Path.Combine(root, "AddIn"));
        Directory.CreateDirectory(folder);
        var target = Plain(Path.Combine(folder, "NADABAS.xlam"));
        using var source = version == baseline
            ? File.OpenRead(Plain(Path.Combine(root, "NADABAS.xlam")))
            : VerifySlot(version, out _);
        source.Position = 0;
        var bytes = Bytes(source, WorkbookRelease.MaxBytes);
        var digest = WorkbookRelease.Digest(bytes);
        if (version == baseline && digest != BaselineDigest) throw new IOException("Unexpected baseline.");
        if (version != baseline) WorkbookPilotApproval.RequireRelease(version, digest);
        verifyPublisher(source.Name);

        if (File.Exists(target))
        {
            using var current = File.OpenRead(target);
            var previous = WorkbookRelease.Digest(Bytes(current, WorkbookRelease.MaxBytes));
            if (previous != BaselineDigest && previous != WorkbookPilotApproval.Hash)
                throw new IOException("Unknown file at the Excel add-in location.");
        }

        if (operation == Operation.Install && state.Trial != "")
        {
            state.Blocked = state.Trial;
            state.Trial = "";
        }
        if (operation != Operation.Install)
        {
            state.Previous = operation == Operation.Update ? state.Active : "";
            state.Active = version;
            state.Trial = state.Pending = "";
            state.Paused = operation == Operation.Restore;
        }
        ReplaceAndCommit(target, bytes, state, excelClosed);
        return version;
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
