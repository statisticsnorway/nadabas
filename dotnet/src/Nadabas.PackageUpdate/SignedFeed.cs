using System.Text;
using System.Xml;
using System.Xml.Linq;
using NetSparkleUpdater.Enums;
using NetSparkleUpdater.SignatureVerifiers;

namespace Nadabas.PackageUpdate;

internal sealed record UpdateChannel(string Feed, string PublicKey,
    string[]? AdditionalPublicKeys = null, string[]? RevokedPublicKeys = null)
{
    internal string[] TrustedKeys() => ReleaseKeys.Trusted(PublicKey, AdditionalPublicKeys, RevokedPublicKeys);

    internal bool Verify(string signature, byte[] content) => TrustedKeys().Any(key =>
        new Ed25519Checker(SecurityMode.Strict, key).VerifySignature(signature, content) == ValidationResult.Valid);

    internal static UpdateChannel Bundled()
    {
        using var stream = typeof(UpdateChannel).Assembly.GetManifestResourceStream("Nadabas.UpdateChannel.json")!;
        return System.Text.Json.JsonSerializer.Deserialize<UpdateChannel>(stream)!;
    }
}

internal sealed record FeedRelease(string Version, Uri Url, long Length, string Signature);

// NetSparkle's appcast/signature format, with explicit network and size bounds.
// Trust comes only from the signed updater assembly, never a downloaded sidecar.
internal sealed class SignedFeed(HttpClient http, UpdateChannel channel)
{
    internal const int MaximumPackageBytes = 128 * 1024 * 1024;
    internal const int MaximumFeedBytes = 1024 * 1024;
    private static readonly XNamespace Sparkle = "http://www.andymatuschak.org/xml-namespaces/sparkle";

    internal static void RequireUrl(Uri url, bool redirect = false) => ReleaseTransport.RequireUrl(url, redirect);

    internal Task<byte[]> ReadBounded(Uri url, int limit, CancellationToken cancellation) =>
        ReleaseTransport.ReadBounded(http, url, limit, cancellation);

    internal async Task<FeedRelease?> Discover(string current, string? pin, CancellationToken cancellation)
    {
        _ = channel.TrustedKeys();
        var uri = new Uri(channel.Feed);
        var feed = await ReadBounded(uri, MaximumFeedBytes, cancellation).ConfigureAwait(false);
        var signature = Encoding.UTF8.GetString(await ReadBounded(new Uri(channel.Feed + ".signature"), 1024, cancellation).ConfigureAwait(false)).Trim();
        if (!channel.Verify(signature, feed)) throw new IOException("Feed signature rejected.");
        return Select(feed, current, pin);
    }

    internal static FeedRelease? Select(byte[] verifiedFeed, string current, string? pin)
    {
        using var input = new MemoryStream(verifiedFeed);
        using var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MaximumFeedBytes });
        var document = XDocument.Load(reader);
        if (document.Root?.Name != "rss") throw new IOException("Invalid appcast.");
        var releases = new List<FeedRelease>();
        foreach (var item in document.Root.Elements("channel").Elements("item"))
        {
            if (item.Element(Sparkle + "channel") is { Value: not "stable" }) continue;
            foreach (var enclosure in item.Elements("enclosure"))
            {
                if ((string?)enclosure.Attribute(Sparkle + "os") is not (null or "windows" or "win")) continue;
                var version = (string?)enclosure.Attribute(Sparkle + "version") ?? throw new IOException("Missing package version.");
                var parsed = PackageRules.Normalize(version);
                if (parsed <= PackageRules.Normalize(current) || (pin is not null && parsed != PackageRules.Normalize(pin))) continue;
                var url = new Uri((string?)enclosure.Attribute("url") ?? "", UriKind.Absolute);
                RequireUrl(url);
                if (!long.TryParse((string?)enclosure.Attribute("length"), out var length) || length <= 0 || length > MaximumPackageBytes)
                    throw new IOException("Invalid package size.");
                var signature = (string?)enclosure.Attribute(Sparkle + "signature") ?? (string?)enclosure.Attribute(Sparkle + "edSignature") ?? "";
                if (Convert.FromBase64String(signature).Length != 64) throw new IOException("Invalid package signature.");
                releases.Add(new(version, url, length, signature));
            }
        }
        var selected = releases.OrderByDescending(x => PackageRules.Normalize(x.Version)).FirstOrDefault();
        if (selected is not null && releases.Count(x => PackageRules.Normalize(x.Version) == PackageRules.Normalize(selected.Version)) != 1)
            throw new IOException("Ambiguous release version.");
        return selected;
    }

    internal async Task<byte[]> Download(FeedRelease release, CancellationToken cancellation)
    {
        var bytes = await ReadBounded(release.Url, checked((int)release.Length), cancellation).ConfigureAwait(false);
        if (bytes.LongLength != release.Length || !channel.Verify(release.Signature, bytes))
            throw new IOException("Downloaded package signature or length rejected.");
        return bytes;
    }
}
