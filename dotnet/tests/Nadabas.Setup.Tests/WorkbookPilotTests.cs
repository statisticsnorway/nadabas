using Chaos.NaCl;
using Nadabas.PackageUpdate;

namespace Nadabas.Setup.Tests;

public sealed class WorkbookPilotTests : IDisposable
{
    private const string Baseline = "6.02.014", Update = "6.02.015";
    private readonly string root = Directory.CreateTempSubdirectory("nadabas-workbook-").FullName;
    private readonly byte[] signingKey;
    private readonly WorkbookPilotStore store;
    private static readonly byte[] Bytes = [1, 2, 3, 4];

    public WorkbookPilotTests()
    {
        Ed25519.KeyPairFromSeed(out var key, out signingKey, System.Security.Cryptography.RandomNumberGenerator.GetBytes(32));
        store = new WorkbookPilotStore(root, Baseline, [Convert.ToBase64String(key)]);
    }

    private void Stage(string version = Update) => store.Stage(WorkbookRelease.Sign(version, Bytes, signingKey), Bytes, _ => { });

    [Fact]
    public void InterruptedDownloadAndUntrustedPublisherLeaveActiveVersionIntact()
    {
        var proof = WorkbookRelease.Sign(Update, Bytes, signingKey);
        Assert.Throws<IOException>(() => store.Stage(proof, [1], _ => { }));
        Assert.Throws<IOException>(() => store.Stage(proof, Bytes, _ => throw new IOException("publisher rejected")));
        proof[0] ^= 1;
        Assert.Throws<IOException>(() => store.Stage(proof, Bytes, _ => { }));
        Assert.Equal((Baseline, "", "", false), store.Status());
    }

    [Fact]
    public void TerminatedExcelRestoresPreviousAndDoesNotRetryFailedVersion()
    {
        Stage();
        var trial = store.Begin(_ => true);
        Assert.Equal(Update, trial.version);
        trial.session.Dispose(); // Excel died before VBA startup returned.
        var next = store.Begin(_ => true);
        using var session = next.session;
        Assert.Equal(Baseline, next.version);
        Stage();
        Assert.Equal((Baseline, "", Update, false), store.Status());
    }

    [Fact]
    public async Task BriefWindowsJournalLockDoesNotLoseTheVerifiedUpdate()
    {
        if (!OperatingSystem.IsWindows()) return;
        var state = Path.Combine(store.Cache, "state");
        File.WriteAllText(state, "6.02.014|||||0");
        using var held = File.Open(state, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var staging = Task.Run(() => Stage());
        try
        {
            Assert.True(SpinWait.SpinUntil(() => File.Exists(state + ".new"), TimeSpan.FromSeconds(5)));
            await Task.Delay(60);
        }
        finally { held.Dispose(); }
        await staging;
        Assert.Equal((Baseline, Update, "", false), store.Status());
        Assert.False(File.Exists(state + ".new"));
    }

    [Fact]
    public void ManualRetryMustVerifyTheExactBlockedReleaseBeforeChangingState()
    {
        Stage();
        var trial = store.Begin(_ => true);
        trial.session.Dispose();
        store.Failed(Update);
        var proof = WorkbookRelease.Sign(Update, Bytes, signingKey);
        Assert.Throws<IOException>(() => store.StageChecked(proof, [9], _ => { }, Update));
        Assert.Throws<IOException>(() => store.StageChecked(proof, Bytes, _ => throw new IOException(), Update));
        Assert.Throws<IOException>(() => store.StageChecked(proof, Bytes, _ => { }, "6.02.016"));
        Assert.Equal((Baseline, "", Update, false), store.Status());
        store.StageChecked(proof, Bytes, _ => { }, Update);
        Assert.Equal((Baseline, Update, "", false), store.Status());
    }

    [Fact]
    public void RestoreDuringRetryRetainsBothPauseAndBlock()
    {
        Stage();
        var trial = store.Begin(_ => true);
        trial.session.Dispose();
        store.Failed(Update);
        var proof = WorkbookRelease.Sign(Update, Bytes, signingKey);
        store.StageChecked(proof, Bytes, _ => store.Restore(), Update);
        Assert.Equal((Baseline, "", Update, true), store.Status());
    }

    [Fact]
    public void PolicyAndOtherSessionsDeferActivation()
    {
        Stage();
        var first = store.Begin(_ => false);
        Assert.Equal(Baseline, first.version);
        if (OperatingSystem.IsWindows())
        {
            var other = store.Begin(_ => true);
            Assert.Equal(Baseline, other.version);
            other.session.Dispose();
        }
        first.session.Dispose();
        var trial = store.Begin(_ => true);
        using var session = trial.session;
        Assert.Equal(Update, trial.version);
        if (OperatingSystem.IsWindows()) Assert.Throws<IOException>(() => store.Begin(_ => true));
        store.Started(trial.version);
        Assert.Equal(Update, store.Status().active);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RecoverLastWorkingVersionAfterTwoUpdates(bool manual)
    {
        foreach (var version in new[] { Update, "6.02.016" })
        {
            Stage(version);
            var trial = store.Begin(_ => true);
            using var session = trial.session;
            using var verified = store.VerifySlot(version, out var release);
            Assert.Equal(version, release.Version);
            store.Started(trial.version);
        }
        if (manual) { store.Restore(); store.Restore(); }
        else store.Failed("6.02.016");
        var next = store.Begin(_ => true);
        using var restored = next.session;
        Assert.Equal(Update, next.version);
        Assert.Equal(manual, store.Status().paused);
    }

    [Fact]
    public void TamperedSlotCannotLoadAndCorruptJournalSelectsBaseline()
    {
        Stage();
        File.WriteAllBytes(Path.Combine(store.Cache, Update, "NADABAS.xlam"), [4, 3, 2, 1]);
        Assert.Throws<IOException>(() => store.VerifySlot(Update, out _));
        File.WriteAllText(Path.Combine(store.Cache, "state"), "interrupted");
        var next = store.Begin(_ => true);
        using var session = next.session;
        Assert.Equal(Baseline, next.version);
        Assert.True(store.Status().paused);
    }

    public void Dispose() => Directory.Delete(root, recursive: true);
}
