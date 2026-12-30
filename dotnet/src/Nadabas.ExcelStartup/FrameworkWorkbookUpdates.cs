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

        internal static async Task<FrameworkDownloadStatus> Download(string root, string baseline, bool manual,
            CancellationToken token, Func<HttpMessageHandler> handler, Action<string, CancellationToken> verifyPublisher,
            string? retryVersion = null)
        {
            var policy = UpdatePolicy.Read();
            if (!policy.Enabled || (!manual && !policy.Automatic)) return new() { Status = "disabled" };
            var keys = TrustedKeys();
            var store = new WorkbookPilotStore(root, baseline, keys);
            var state = store.Status();
            if (state.paused) return new() { Status = "paused" };
            if (retryVersion != null && (!manual || retryVersion != state.blocked || state.pending != ""))
                return new() { Status = "blocked" };
            if (state.pending != "" && MayActivate(state.pending)) return new() { Status = "ready", Version = state.pending };
            var check = WorkbookPilotStore.Plain(Path.Combine(store.Cache, "last-check"));
            FileStream gate;
            try { gate = new FileStream(check, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException error) when ((error.HResult & 0xffff) is 32 or 33) { return new() { Status = "checking" }; }
            using (gate)
            {
                if (!manual && gate.Length == sizeof(long))
                {
                    var ticks = new BinaryReader(gate).ReadInt64();
                    var age = DateTime.UtcNow.Ticks - ticks;
                    if (age >= 0 && age < TimeSpan.FromHours(6).Ticks) return new() { Status = "deferred" };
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
                    var receipt = await ReleaseTransport.ReadBounded(http, new Uri(WorkbookRelease.DirectoryUrl + WorkbookRelease.Receipt), 1024, deadline.Token).ConfigureAwait(false);
                    failure = "release-invalid";
                    var release = WorkbookRelease.Read(receipt, keys);
                    // An older release may still be blocked by a previous installation.
                    if (Version.Parse(release.Version) <= Version.Parse(state.active))
                        return new() { Status = "up-to-date", Version = state.active };
                    if (release.Version == state.blocked && retryVersion == null)
                        return new() { Status = "blocked", Version = release.Version };
                    if (retryVersion != null && retryVersion != release.Version) return new() { Status = "blocked" };
                    if (!MayActivate(release.Version)) return new() { Status = "disabled" };
                    failure = "workbook-download";
                    var bytes = await ReleaseTransport.ReadBounded(http, new Uri(WorkbookRelease.DirectoryUrl + "NADABAS.xlam"), release.Length, deadline.Token).ConfigureAwait(false);
                    failure = "local-failed";
                    UpdatePolicy.Read().RequireAllowed(manual, release.Version);
                    store.StageChecked(receipt, bytes, path =>
                    {
                        failure = "publisher-failed";
                        verifyPublisher(path, deadline.Token);
                        failure = "local-failed";
                    }, retryVersion);
                    var after = store.Status();
                    if (after.paused) return new() { Status = "paused" };
                    if (after.blocked == release.Version) return new() { Status = "blocked", Version = release.Version };
                    var pending = after.pending;
                    return pending == "" ? new() { Status = "up-to-date" } : new() { Status = "ready", Version = pending };
                }
                catch (Exception) when (!token.IsCancellationRequested)
                {
                    return new() { Status = failure };
                }
            }
        }
    }
}
#endif
