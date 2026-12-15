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

        internal static async Task<FrameworkDownloadStatus> Check(string root, bool manual, CancellationToken token)
        {
            var policy = UpdatePolicy.Read();
            if (!policy.Enabled || (!manual && !policy.Automatic)) return new() { Status = "disabled" };
            var keys = TrustedKeys();
            var store = new WorkbookPilotStore(root, FrameworkVbaWorkbook.Version, keys);
            var state = store.Status();
            if (state.paused) return new() { Status = "paused" };
            if (state.pending != "" && MayActivate(state.pending)) return new() { Status = "ready", Version = state.pending };
            var check = WorkbookPilotStore.Plain(Path.Combine(store.Cache, "last-check"));
            FileStream gate;
            try { gate = new FileStream(check, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
            catch (IOException) { return new() { Status = "checking" }; }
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
                using var http = new HttpClient(FrameworkReleaseCheck.CreateHandler(ServicePointManager.SecurityProtocol));
                http.DefaultRequestHeaders.UserAgent.ParseAdd("NADABAS-Workbook/1");
                var receipt = await ReleaseTransport.ReadBounded(http, new Uri(WorkbookRelease.DirectoryUrl + WorkbookRelease.Receipt), 1024, deadline.Token).ConfigureAwait(false);
                var release = WorkbookRelease.Read(receipt, keys);
                if (release.Version == state.blocked) return new() { Status = "blocked", Version = release.Version };
                if (Version.Parse(release.Version) <= Version.Parse(state.active) || !MayActivate(release.Version))
                    return new() { Status = "up-to-date" };
                var bytes = await ReleaseTransport.ReadBounded(http, new Uri(WorkbookRelease.DirectoryUrl + "NADABAS.xlam"), release.Length, deadline.Token).ConfigureAwait(false);
                UpdatePolicy.Read().RequireAllowed(manual, release.Version);
                var verifier = new FrameworkPackageClient(root);
                store.Stage(receipt, bytes, path => verifier.VerifyWorkbookPublisher(path, deadline.Token));
                var pending = store.Status().pending;
                return pending == "" ? new() { Status = "up-to-date" } : new() { Status = "ready", Version = pending };
            }
        }
    }
}
#endif
