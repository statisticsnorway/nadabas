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
    internal static UpdatePolicy Read() => new();
    internal void RequireAllowed(bool manual, string version) { }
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
    private const string First = "6.02.018", Second = "6.02.019";
    private string Active => Path.Combine(root, "AddIn", "NADABAS.xlam");

    public ChannelTests()
    {
        Ed25519.KeyPairFromSeed(out var key, out secret, RandomNumberGenerator.GetBytes(32));
        keys = [Convert.ToBase64String(key)];
        store = new(root, BundledVersion, keys);
    }

    private sealed class Feed(string number, byte[] bytes, byte[] receipt, byte[] catalog) : HttpMessageHandler
    {
        internal int Requests;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            Requests++;
            string directory = "https://github.com/statisticsnorway/nadabas/releases/download/workbook-pilot-" + number + "/";
            var assets = new[] { WorkbookRelease.Receipt, PilotChannel.Catalog, "NADABAS.xlam" }
                .Select(name => new { name, state = "uploaded" });
            var listing = new[] { new { tag_name = "workbook-pilot-" + number, draft = false, prerelease = true, assets } };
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

    private Feed Publish(string version, string? tag = null, bool badCatalog = false)
    {
        byte[] bytes = Encoding.ASCII.GetBytes("Fixture " + version);
        var proof = WorkbookRelease.Sign(version, bytes, secret);
        return new(tag ?? version, bytes, proof, badCatalog ? [0] : SHA256.HashData(proof));
    }

    private async Task<string?> Check(Feed feed)
    {
        File.Delete(Path.Combine(store.Cache, "last-check-pilot-channel"));
        var result = await FrameworkWorkbookUpdates.DownloadApproved(root, BundledVersion, false, CancellationToken.None,
            () => feed, (_, _) => { }, null, keys);
        return result.Status;
    }

    private void Apply(string number) =>
        Assert.Equal(number, store.Deploy(Operation.Update, () => true, _ => { }, false, number));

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
        store.VerifyOffer(Second, _ => { });
        File.WriteAllBytes(Path.Combine(store.Cache, Second, PilotChannel.Catalog), [1]);
        Assert.Throws<IOException>(() => Apply(Second));
        Assert.Equal(original, File.ReadAllBytes(Active));
    }

    public void Dispose()
    {
        CryptographicOperations.ZeroMemory(secret);
        Directory.Delete(root, true);
    }
}
