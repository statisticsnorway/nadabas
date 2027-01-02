namespace Nadabas.PackageUpdate;

internal static partial class PackageRules
{
    internal static Version Normalize(string value)
    {
        var version = Version.Parse(value);
        return new(version.Major, version.Minor, Math.Max(0, version.Build), Math.Max(0, version.Revision));
    }
}
