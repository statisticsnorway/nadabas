using System.Net;
using System.Net.Http;

namespace Nadabas.PackageUpdate;

internal static class ReleaseTransport
{
    private const string Repository = "/statisticsnorway/nadabas/releases/";

    internal static void RequireUrl(Uri url, bool redirect = false)
    {
        if (url.Scheme != "https" || !url.IsDefaultPort || url.UserInfo.Length != 0 || url.Fragment.Length != 0)
            throw new IOException("Updates require an approved HTTPS URL.");
        if (url.Host == "github.com" && url.AbsolutePath.StartsWith(Repository, StringComparison.Ordinal) &&
            (url.AbsolutePath.StartsWith(Repository + "download/", StringComparison.Ordinal) ||
             url.AbsolutePath.StartsWith(Repository + "latest/download/", StringComparison.Ordinal))) return;
        if (redirect && url.Host == "release-assets.githubusercontent.com") return;
        throw new IOException("Update URL is outside the approved release repository.");
    }

    internal static async Task<byte[]> ReadBounded(HttpClient http, Uri url, int limit, CancellationToken cancellation)
    {
        RequireUrl(url);
        for (var redirect = 0; redirect <= 5; redirect++)
        {
            RequireUrl(url, redirect > 0);
            using var response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellation).ConfigureAwait(false);
            if (response.StatusCode is HttpStatusCode.Moved or HttpStatusCode.Redirect or HttpStatusCode.RedirectMethod or HttpStatusCode.TemporaryRedirect or (HttpStatusCode)308)
            {
                url = new Uri(url, response.Headers.Location ?? throw new IOException("Redirect lacks a destination."));
                continue;
            }
            return await ReadBody(response, limit, cancellation).ConfigureAwait(false);
        }
        throw new IOException("Too many update redirects.");
    }

    internal static async Task<byte[]> ReadBody(HttpResponseMessage response, int limit, CancellationToken cancellation)
    {
        response.EnsureSuccessStatusCode();
        if (response.Content.Headers.ContentLength > limit) throw new IOException("Update response is too large.");
        using var input = await response.Content.ReadAsStreamAsync().ConfigureAwait(false);
        using var output = new MemoryStream();
        var buffer = new byte[65536];
        int count;
        while ((count = await input.ReadAsync(buffer, 0, buffer.Length, cancellation).ConfigureAwait(false)) != 0)
        {
            if (output.Length + count > limit) throw new IOException("Update response exceeded its size limit.");
            output.Write(buffer, 0, count);
        }
        return output.ToArray();
    }
}
