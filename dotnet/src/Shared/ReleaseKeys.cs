namespace Nadabas.PackageUpdate;

internal static class ReleaseKeys
{
    internal static string[] Trusted(string publicKey, string[]? additional, string[]? revokedKeys)
    {
        var configured = new[] { publicKey }.Concat(additional ?? []).ToArray();
        var revoked = revokedKeys ?? [];
        foreach (var key in configured.Concat(revoked))
        {
            var bytes = Convert.FromBase64String(key);
            if (bytes.Length != 32 || Convert.ToBase64String(bytes) != key)
                throw new IOException("Invalid update verification key.");
        }
        var trusted = configured.Except(revoked, StringComparer.Ordinal).Distinct(StringComparer.Ordinal).ToArray();
        if (trusted.Length == 0) throw new IOException("No trusted update verification keys.");
        return trusted;
    }
}
