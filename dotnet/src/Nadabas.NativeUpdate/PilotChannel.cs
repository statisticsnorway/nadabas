#if NADABAS_DISCOVERY
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace Nadabas.PackageUpdate;

// GitHub provides discovery only. Never follow URLs or trust hashes from the list.
internal sealed class PilotChannel
{
    private const string Index = "https://api.github.com/repos/statisticsnorway/nadabas/releases?per_page=50";
    internal const string Catalog = "workbook-v1.cat";
    internal const int CatalogLimit = 256 * 1024;
    internal string Number { get; }
    internal string DirectoryUrl { get; }
    internal WorkbookRelease.Track Channel { get; }

    private PilotChannel(string number, string tag, WorkbookRelease.Track channel)
    {
        Channel = channel;
        Number = number;
        DirectoryUrl = "https://github.com/statisticsnorway/nadabas/releases/download/" + tag + "/";
    }

    [DataContract]
    private sealed class Publication
    {
        [DataMember(Name = "tag_name")] public string? Tag { get; set; }
        [DataMember(Name = "draft")] public bool? Draft { get; set; }
        [DataMember(Name = "prerelease")] public bool? Prerelease { get; set; }
        [DataMember(Name = "assets")] public Asset[]? Assets { get; set; }
    }

    [DataContract]
    private sealed class Asset
    {
        [DataMember(Name = "name")] public string? Name { get; set; }
        [DataMember(Name = "state")] public string? State { get; set; }
    }

    private static PilotChannel? Candidate(Publication item)
    {
        var tag = item.Tag;
        if (item.Draft != false || item.Prerelease == null || tag == null || item.Assets == null) return null;
        bool Uploaded(string name) => item.Assets.Count(a => a.Name == name && a.State == "uploaded") == 1;
        if (!Uploaded(WorkbookRelease.Receipt) || !Uploaded("NADABAS.xlam")) return null;
        var preview = item.Prerelease.Value;
        var prefix = preview ? WorkbookRelease.PreviewPrefix : WorkbookRelease.StablePrefix;
        if (!tag.StartsWith(prefix, StringComparison.Ordinal) || !Uploaded(Catalog)) return null;
        string number;
        try { number = WorkbookRelease.RequireVersion(tag.Substring(prefix.Length)); }
        catch (IOException) { return null; }
        return new(number, tag, preview ? WorkbookRelease.Track.Preview : WorkbookRelease.Track.Stable);
    }

    internal static PilotChannel? Select(byte[] json, string? pin, bool includePreview)
    {
        using var data = new MemoryStream(json);
        var serializer = new DataContractJsonSerializer(typeof(Publication[]),
            new DataContractJsonSerializerSettings { MaxItemsInObjectGraph = 8192 });
        var items = (Publication[])serializer.ReadObject(data)!;
        var releases = items.Select(Candidate).OfType<PilotChannel>()
            .Where(r => r.Channel == WorkbookRelease.Track.Stable || includePreview)
            .OrderByDescending(r => Version.Parse(r.Number)).ThenBy(r => r.Channel).ToList();
        if (releases.Count == 0) return null;
        return pin == null ? releases[0] :
            releases.FirstOrDefault(r => PackageRules.Normalize(r.Number) == PackageRules.Normalize(pin)) ?? releases[0];
    }

    internal static async Task<PilotChannel?> Discover(HttpClient http, UpdatePolicy policy, CancellationToken token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, Index);
        request.Headers.Accept.ParseAdd("application/vnd.github+json");
        using var response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, token).ConfigureAwait(false);
        var json = await ReleaseTransport.ReadBody(response, 2 * 1024 * 1024, token).ConfigureAwait(false);
        return Select(json, policy.PinnedVersion, policy.IncludePreview);
    }
}
#endif
