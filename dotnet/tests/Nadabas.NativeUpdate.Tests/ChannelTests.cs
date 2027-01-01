using System.Net;
using System.Security.Cryptography;
using System.Text;
using Chaos.NaCl;
using Nadabas.ExcelStartup;
using Xunit;
using static Nadabas.PackageUpdate.WorkbookPilotStore;

namespace Nadabas.PackageUpdate;

// The cross-platform fixture simulates only Windows policy and catalog
// membership. The Windows rehearsal exercises the actual trust provider.
internal sealed record UpdatePolicy(bool Enabled = true, bool Automatic = true, string? PinnedVersion = null)
{
    internal bool IncludePreview { get; init; }
    internal static readonly AsyncLocal<UpdatePolicy?> Current = new();
    internal static UpdatePolicy Read() => Current.Value ?? new();
    internal void RequireAllowed(bool manual, string? version = null)
    {
        if (!Enabled || (!manual && !Automatic) ||
            (PinnedVersion != null && version != null && PinnedVersion != version))
            throw new IOException("Policy denied this update.");
    }
}

internal static class PublisherTrust
{
    internal static void VerifyCatalog(string path, FileStream proof)
    {
        proof.Position = 0;
        if (!File.ReadAllBytes(path).SequenceEqual(SHA256.HashData(proof)))
            throw new IOException("Simulated catalog rejected this receipt.");
    }
}

public sealed class ChannelTests : IDisposable
{
    private readonly string root = Directory.CreateTempSubdirectory("nadabas-channel-").FullName;
    private readonly byte[] secret;
    private readonly string[] keys;
    private readonly WorkbookPilotStore store;
    private const string First = "6.02.020", Second = "6.02.021";
    private string Active => Path.Combine(root, "AddIn", "NADABAS.xlam");

    public ChannelTests()
    {
        Ed25519.KeyPairFromSeed(out var key, out secret, RandomNumberGenerator.GetBytes(32));
        keys = [Convert.ToBase64String(key)];
        store = new(root, BundledVersion, keys);
    }

    private sealed class Feed(string number, byte[] bytes, byte[] receipt, byte[] catalog, bool preview) : HttpMessageHandler
    {
        internal int Requests;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            Requests++;
            var tag = (preview ? "workbook-preview-" : "workbook-stable-") + number;
            string directory = "https://github.com/statisticsnorway/nadabas/releases/download/" + tag + "/";
            var assets = new[] { WorkbookRelease.Receipt, PilotChannel.Catalog, "NADABAS.xlam" }
                .Select(name => new { name, state = "uploaded" });
            var listing = new[] { new { tag_name = tag, draft = false, prerelease = preview, assets } };
            var url = request.RequestUri!.AbsoluteUri;
            var data = url == "https://api.github.com/repos/statisticsnorway/nadabas/releases?per_page=50"
                ? System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(listing)
                : url == directory + WorkbookRelease.Receipt ? receipt
                : url == directory + PilotChannel.Catalog ? catalog
                : url == directory + "NADABAS.xlam" ? bytes
                : throw new IOException("Unexpected request.");
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(data) });
        }
    }

    private Feed Publish(string version, string? tag = null, bool badCatalog = false,
        bool preview = false, WorkbookRelease.Track? signedTrack = null)
    {
        byte[] bytes = Encoding.ASCII.GetBytes("Fixture " + version);
        var proof = WorkbookRelease.Sign(version, bytes, secret, signedTrack ??
            (preview ? WorkbookRelease.Track.Preview : WorkbookRelease.Track.Stable));
        return new(tag ?? version, bytes, proof, badCatalog ? [0] : SHA256.HashData(proof), preview);
    }

    private async Task<string?> Check(Feed feed, bool manual = false, bool resetTimer = true)
    {
        if (resetTimer) File.Delete(Path.Combine(store.Cache,
            UpdatePolicy.Read().IncludePreview ? "last-check-preview" : "last-check-stable"));
        var result = await FrameworkWorkbookUpdates.DownloadApproved(root, BundledVersion, manual, CancellationToken.None,
            () => feed, (_, _) => { }, null, keys);
        return result.Status;
    }

    private void Apply(string number, bool manual = false) =>
        Assert.Equal(number, store.Deploy(Operation.Update, () => true, _ => { }, manual, number));

    [Fact]
    public async Task TwoUpdatesThenRepairAndOfflineRestore()
    {
        Assert.Equal("ready", await Check(Publish(First)));
        Apply(First);
        var previous = File.ReadAllBytes(Active);
        Assert.Equal("ready", await Check(Publish(Second)));
        Assert.Throws<IOException>(() => Apply(First));
        Apply(Second);
        Assert.Equal(Second, store.Deploy(Operation.Install, () => true, _ => { }));
        store.VerifyInstalled(_ => { });
        var replay = Publish(First);
        Assert.Equal("up-to-date", await Check(replay));
        Assert.Equal(1, replay.Requests);
        Assert.Equal(First, store.Deploy(Operation.Restore, () => true, _ => { }));
        Assert.Equal(previous, File.ReadAllBytes(Active));
        Assert.True(store.Status().paused);
    }

    [Fact]
    public async Task SkipSuppressesOnlyThatVersion()
    {
        Assert.Equal("ready", await Check(Publish(First)));
        store.Skip(First);
        var skipped = Publish(First);
        Assert.Equal("skipped", await Check(skipped));
        Assert.Equal(1, skipped.Requests);
        Assert.Equal("ready", await Check(Publish(Second)));
        Apply(Second);
    }

    [Fact]
    public async Task ANewerReleaseReplacesADismissedOffer()
    {
        Assert.Equal("ready", await Check(Publish(First)));
        Assert.Equal("ready", await Check(Publish(Second)));
        Assert.Equal(Second, store.Status().pending);
        Assert.Throws<IOException>(() => Apply(First));
        Apply(Second);
    }

    [Fact]
    public async Task RejectMismatchesBeforeAndAfterApproval()
    {
        Assert.Equal("release-invalid", await Check(Publish(First, tag: Second)));
        Assert.NotEqual("ready", await Check(Publish(First, badCatalog: true)));
        Assert.Equal("", store.Status().pending);
        Assert.Equal("ready", await Check(Publish(First)));
        Apply(First);
        var original = File.ReadAllBytes(Active);
        Assert.Equal("ready", await Check(Publish(Second)));
        Assert.False(store.VerifyOffer(Second, _ => { }));
        File.WriteAllBytes(Path.Combine(store.Cache, Second, PilotChannel.Catalog), [1]);
        Assert.Throws<IOException>(() => Apply(Second));
        Assert.Equal(original, File.ReadAllBytes(Active));
    }

    [Fact]
    public async Task DefaultIgnoresPreviewEvenWhenPinnedOrManual()
    {
        var feed = Publish(First, preview: true);
        UpdatePolicy.Current.Value = new(PinnedVersion: First);
        Assert.Equal("no-release", await Check(feed, manual: true));
        Assert.Equal(1, feed.Requests);
        Assert.Equal("", store.Status().pending);
        UpdatePolicy.Current.Value = new() { IncludePreview = true };
        Assert.Equal("ready", await Check(Publish(First, preview: true), resetTimer: false));
        Apply(First);
        Assert.Equal("ready", await Check(Publish(Second)));
        Apply(Second);
    }

    [Fact]
    public async Task SignedChannelMustMatchThePublication()
    {
        Assert.Equal("release-invalid", await Check(Publish(First, signedTrack: WorkbookRelease.Track.Preview)));
        Assert.Equal("release-invalid", await Check(Publish(First, signedTrack: WorkbookRelease.Track.Legacy)));
        UpdatePolicy.Current.Value = new() { IncludePreview = true };
        Assert.Equal("release-invalid", await Check(Publish(First, preview: true, signedTrack: WorkbookRelease.Track.Stable)));
        Assert.Equal("", store.Status().pending);
        var proof = WorkbookRelease.Sign(First, [2], secret, WorkbookRelease.Track.Preview);
        var tampered = Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(proof).Replace("/preview", "/stable"));
        Assert.Throws<IOException>(() => WorkbookRelease.Read(tampered, keys));
    }

    [Fact]
    public async Task SwitchingBackToStableRejectsStagedPreviewIncludingOffline()
    {
        UpdatePolicy.Current.Value = new() { IncludePreview = true };
        Assert.Equal("ready", await Check(Publish(Second, preview: true)));
        Assert.True(store.VerifyOffer(Second, _ => { }));
        UpdatePolicy.Current.Value = new();
        Assert.Throws<IOException>(() => store.VerifyOffer(Second, _ => { }));
        Assert.Throws<IOException>(() => Apply(Second));
        Assert.Equal("ready", await Check(Publish(First), resetTimer: false));
        Apply(First);
        Assert.Equal(First, store.Status().active);
    }

    [Fact]
    public async Task RestoreNeedsExplicitVerifiedResumeAndPreservesOtherRestrictions()
    {
        Assert.Equal("ready", await Check(Publish(First)));
        Apply(First);
        Assert.Equal("ready", await Check(Publish(Second)));
        Apply(Second);
        Assert.Equal(First, store.Deploy(Operation.Restore, () => true, _ => { }));
        var offline = Publish(Second);
        Assert.Equal("paused", await Check(offline, manual: true));
        Assert.Equal("paused", await Check(offline));
        Assert.Equal(0, offline.Requests);
        Assert.Throws<IOException>(() => store.Resume(Second, _ => { }));
        Assert.Throws<IOException>(() => store.Resume(First, _ => throw new IOException("Rejected publisher.")));
        UpdatePolicy.Current.Value = new(Enabled: false);
        Assert.Throws<IOException>(() => store.Resume(First, _ => { }));
        Assert.True(store.Status().paused);
        UpdatePolicy.Current.Value = new(Automatic: false);
        store.Resume(First, _ => { });
        Assert.False(store.Status().paused);
        Assert.Equal(First, store.Status().active);
        Assert.Equal("disabled", await Check(offline));
        Assert.Equal("ready", await Check(offline, manual: true));
        Assert.Throws<IOException>(() => store.Resume(First, _ => { }));
        Apply(Second, manual: true);
    }

    [Fact]
    public void ResumeNeverRewritesAnInvalidJournal()
    {
        var journal = Path.Combine(store.Cache, "state");
        File.WriteAllText(journal, "incomplete");
        Assert.True(store.Status().paused);
        Assert.Throws<IOException>(() => store.Resume(BundledVersion, _ => { }));
        Assert.Equal("incomplete", File.ReadAllText(journal));
    }

    [Fact]
    public async Task AutomaticCheckWaitsAndSkipAllowsManualRetry()
    {
        Assert.Equal("ready", await Check(Publish(First)));
        store.Skip(First);
        var wait = Publish(First);
        Assert.Equal("deferred", await Check(wait, resetTimer: false));
        Assert.Equal(0, wait.Requests);
        Assert.Equal("ready", await Check(Publish(First), manual: true, resetTimer: false));
        Assert.Throws<IOException>(() => store.Deploy(Operation.Update, () => false, _ => { }, true, First));
        Assert.Equal(First, store.Status().pending);
        Apply(First, manual: true);
    }

    [Fact]
    public async Task PreviewCanBeVerifiedButCannotBeRestoredAfterOptOut()
    {
        UpdatePolicy.Current.Value = new() { IncludePreview = true };
        Assert.Equal("ready", await Check(Publish(First, preview: true)));
        Apply(First);
        UpdatePolicy.Current.Value = new();
        store.VerifyInstalled(_ => { });
        Assert.Throws<IOException>(() => store.VerifySlot(First, out _, requireChannel: true));
        Assert.Equal("ready", await Check(Publish(Second)));
        Apply(Second);
        Assert.Equal(Second, store.Status().active);
    }

    public void Dispose()
    {
        UpdatePolicy.Current.Value = null;
        CryptographicOperations.ZeroMemory(secret);
        Directory.Delete(root, true);
    }
}
