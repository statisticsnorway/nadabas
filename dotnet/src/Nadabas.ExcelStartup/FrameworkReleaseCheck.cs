using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;

namespace Nadabas.ExcelStartup;

internal sealed class FrameworkReleaseCheck
{
    internal const string Endpoint = "https://api.github.com/repos/statisticsnorway/nadabas/releases/latest";
    internal const string DownloadPage = "https://nadabas.net/nadabas/documents-and-downloads";

    internal static HttpClientHandler CreateHandler(SecurityProtocolType hostProtocols)
    {
        var handler = new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false };
        // CLR hosts without a target framework can default to SSL 3.0 / TLS 1.0.
        // The legacy flag combinations are below TLS 1.2; zero selects OS defaults.
        if (hostProtocols != SecurityProtocolType.SystemDefault && (int)hostProtocols < (int)SecurityProtocolType.Tls12)
            handler.SslProtocols = SslProtocols.Tls12;
        return handler;
    }

    [DataContract]
    private sealed class Release
    {
        [DataMember(Name = "tag_name")]
        public string? Tag { get; set; }
    }

    internal static string? NormalizeTag(string? tag)
    {
        if (tag is null) return null;
        tag = tag.Trim();
        if (tag.StartsWith("v.", StringComparison.OrdinalIgnoreCase)) tag = tag.Substring(2);
        else if (tag.StartsWith("v", StringComparison.OrdinalIgnoreCase)) tag = tag.Substring(1);
        if (tag.Length == 0 || tag.Any(c => (c < '0' || c > '9') && c != '.')) return null;
        return Version.TryParse(tag, out _) ? tag : null;
    }

    internal static async Task<FrameworkReleaseCheck> FetchAsync(HttpClient client, CancellationToken cancellation)
    {
        try
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, Endpoint);
            request.Headers.UserAgent.ParseAdd("NADABAS/" + FrameworkVbaWorkbook.Version);
            request.Headers.Accept.ParseAdd("application/vnd.github+json");
            using var response = await client.SendAsync(request, cancellation).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                return new FrameworkReleaseCheck(null, "HTTP " + (int)response.StatusCode);

            using var body = await response.Content.ReadAsStreamAsync().ConfigureAwait(false);
            var release = (Release?)new DataContractJsonSerializer(typeof(Release)).ReadObject(body);
            var version = NormalizeTag(release?.Tag);
            return new FrameworkReleaseCheck(version, version is null ? "tag_name" : null);
        }
        catch (OperationCanceledException) when (!cancellation.IsCancellationRequested)
        {
            return new FrameworkReleaseCheck(null, "timeout");
        }
        catch (SerializationException) { return new FrameworkReleaseCheck(null, "JSON"); }
        catch (Exception error) when (error is HttpRequestException or IOException)
        {
            return new FrameworkReleaseCheck(null, TransportDiagnostic(error));
        }
    }

    private static string TransportDiagnostic(Exception error)
    {
        for (Exception? cause = error; cause != null; cause = cause.InnerException)
        {
            if (cause is WebException web)
            {
                switch (web.Status)
                {
                    case WebExceptionStatus.TrustFailure: return "TLS certificate";
                    case WebExceptionStatus.SecureChannelFailure: return "TLS handshake";
                    case WebExceptionStatus.NameResolutionFailure: return "DNS";
                    case WebExceptionStatus.ProxyNameResolutionFailure: return "proxy DNS";
                    case WebExceptionStatus.ConnectFailure: return "connect";
                    case WebExceptionStatus.Timeout: return "timeout";
                }
            }
            if (cause is AuthenticationException) return "TLS handshake";
        }
        return "HTTPS";
    }

    private FrameworkReleaseCheck(string? version, string? error) { VersionText = version; Error = error; }
    internal string? VersionText { get; }
    internal string? Error { get; }
    internal bool IsNewer => VersionText != null && new Version(VersionText) > new Version(FrameworkVbaWorkbook.Version);
}
