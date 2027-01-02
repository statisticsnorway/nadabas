#if NADABAS_COMPACT
using System.Net;
using System.Net.Http;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using Nadabas.PackageUpdate;

namespace System.Runtime.CompilerServices { internal static class IsExternalInit { } }

namespace Nadabas.ExcelStartup
{
    internal static class FrameworkWorkbookUpdates
    {
        [DataContract]
        private sealed class Keys
        {
            [DataMember] public string PublicKey { get; set; } = "";
            [DataMember] public string[]? AdditionalPublicKeys { get; set; }
            [DataMember] public string[]? RevokedPublicKeys { get; set; }
        }

        internal static string[] TrustedKeys()
        {
            using var source = typeof(FrameworkWorkbookUpdates).Assembly.GetManifestResourceStream("Nadabas.UpdateChannel.json")!;
            var keys = (Keys)new DataContractJsonSerializer(typeof(Keys)).ReadObject(source)!;
            return ReleaseKeys.Trusted(keys.PublicKey, keys.AdditionalPublicKeys, keys.RevokedPublicKeys);
        }

        internal static bool MayActivate(string version)
        {
            try { UpdatePolicy.Read().RequireAllowed(true, version); return true; }
            catch (IOException) { return false; }
        }

#if !NADABAS_NATIVE
        internal static Task<FrameworkDownloadStatus> Check(string root, bool manual, CancellationToken token) =>
            Download(root, FrameworkVbaWorkbook.Version, manual, token,
                () => FrameworkReleaseCheck.CreateHandler(ServicePointManager.SecurityProtocol),
                new FrameworkPackageClient(root).VerifyWorkbookPublisher);
#endif

        internal static Task<FrameworkDownloadStatus> Download(string root, string baseline, bool manual,
            CancellationToken token, Func<HttpMessageHandler> handler, Action<string, CancellationToken> verifyPublisher,
            string? retryVersion = null) =>
            DownloadApproved(root, baseline, manual, token, handler, verifyPublisher, retryVersion, TrustedKeys());

        internal static async Task<FrameworkDownloadStatus> DownloadApproved(string root, string baseline, bool manual,
            CancellationToken token, Func<HttpMessageHandler> handler, Action<string, CancellationToken> verifyPublisher,
            string? retryVersion, string[] keys)
        {
            var policy = UpdatePolicy.Read();
            if (!policy.Enabled || (!manual && !policy.Automatic)) return new() { Status = "disabled" };
            var store = new WorkbookPilotStore(root, baseline, keys);
#if NADABAS_DISCOVERY
            store.RefreshPending();
#endif
            var state = store.Status();
            if (state.paused) return new() { Status = "paused" };
#if NADABAS_DISCOVERY
            var lastCheck = policy.IncludePreview ? "last-check-preview" : "last-check-stable";
#else
            const string lastCheck = "last-check";
#endif
            if (retryVersion != null && (!manual || retryVersion != state.blocked || state.pending != ""))
                return new() { Status = "blocked" };
            bool pendingReady = state.pending != "" && MayActivate(state.pending);
#if !NADABAS_DISCOVERY
            if (pendingReady) return new() { Status = "ready", Version = state.pending };
#endif
            var check = WorkbookPilotStore.Plain(Path.Combine(store.Cache, lastCheck));
            FileStream gate;
            try { gate = new FileStream(check, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException error) when ((error.HResult & 0xffff) is 32 or 33) { return new() { Status = "checking" }; }
            using (gate)
            {
                if (!manual && gate.Length == sizeof(long))
                {
                    var ticks = new BinaryReader(gate).ReadInt64();
                    var age = DateTime.UtcNow.Ticks - ticks;
                    if (age >= 0 && age < TimeSpan.FromHours(6).Ticks)
                        return pendingReady ? new() { Status = "ready", Version = state.pending } : new() { Status = "deferred" };
                }
                gate.Position = 0;
                new BinaryWriter(gate).Write(DateTime.UtcNow.Ticks);
                gate.SetLength(sizeof(long));
                gate.Flush(true);
                using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
                deadline.CancelAfter(TimeSpan.FromMinutes(2));
                using var http = new HttpClient(handler());
                http.DefaultRequestHeaders.UserAgent.ParseAdd("NADABAS-Workbook/1");
                // Only a fixed stage code reaches the UI. Exceptions can contain
                // private paths, proxy details or signed redirect URLs.
                string failure = "receipt-download";
                try
                {
                    byte[]? catalog = null;
#if NADABAS_DISCOVERY
                    failure = "release-list";
                    var selected = await PilotChannel.Discover(http, policy, deadline.Token).ConfigureAwait(false);
                    if (selected == null)
                        return new() { Status = "no-release", Version = state.active };
                    if (Version.Parse(selected.Number) <= Version.Parse(state.active))
                        return new() { Status = "up-to-date", Version = state.active };
                    if (!manual && store.Skipped(selected.Number)) return new() { Status = "skipped" };
                    if (!MayActivate(selected.Number)) return new() { Status = "disabled" };
                    if (pendingReady && state.pending == selected.Number)
                        return new() { Status = "ready", Version = state.pending };
                    if (state.pending != "" && Version.Parse(selected.Number) < Version.Parse(state.pending))
                        return new() { Status = "release-invalid" };
                    var directory = selected.DirectoryUrl;
#else
                    const string directory = WorkbookRelease.DirectoryUrl;
#endif
                    failure = "receipt-download";
                    var receipt = await ReleaseTransport.ReadBounded(http, new Uri(directory + WorkbookRelease.Receipt), 1024, deadline.Token).ConfigureAwait(false);
                    failure = "release-invalid";
                    var release = WorkbookRelease.Read(receipt, keys);
#if NADABAS_DISCOVERY
                    if (release.Version != selected.Number || release.Channel != selected.Channel) throw new IOException("The signed version does not match the publication.");
#endif
                    // An older release may still be blocked by a previous installation.
                    if (Version.Parse(release.Version) <= Version.Parse(state.active))
                        return new() { Status = "up-to-date", Version = state.active };
                    if (release.Version == state.blocked && retryVersion == null)
                        return new() { Status = "blocked", Version = release.Version };
                    if (retryVersion != null && retryVersion != release.Version) return new() { Status = "blocked" };
                    if (!MayActivate(release.Version)) return new() { Status = "disabled" };
#if NADABAS_DISCOVERY
                    failure = "catalog-download";
                    catalog = await ReleaseTransport.ReadBounded(http, new Uri(directory + PilotChannel.Catalog),
                        PilotChannel.CatalogLimit, deadline.Token).ConfigureAwait(false);
#endif
                    failure = "workbook-download";
                    var bytes = await ReleaseTransport.ReadBounded(http, new Uri(directory + "NADABAS.xlam"), release.Length, deadline.Token).ConfigureAwait(false);
                    failure = "local-failed";
                    UpdatePolicy.Read().RequireAllowed(manual, release.Version);
                    store.StageChecked(receipt, bytes, path =>
                    {
                        failure = "publisher-failed";
                        verifyPublisher(path, deadline.Token);
                        failure = "local-failed";
                    }, retryVersion, catalog);
                    var after = store.Status();
                    if (after.paused) return new() { Status = "paused" };
                    if (after.blocked == release.Version) return new() { Status = "blocked", Version = release.Version };
                    var pending = after.pending;
                    return pending == "" ? new() { Status = "up-to-date" } : new() { Status = "ready", Version = pending };
                }
                catch (Exception) when (!token.IsCancellationRequested)
                {
                    // A signed, staged release remains usable offline. OfferUpdate
                    // revalidates it before showing the prompt and again on close.
                    if (failure == "release-list" && pendingReady)
                        return new() { Status = "ready", Version = state.pending };
                    return new() { Status = failure };
                }
            }
        }
    }
}
#endif
