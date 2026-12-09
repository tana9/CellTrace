using System.Reflection;

namespace CellTrace.Application.Desktop;

/// <summary>The app's version, as shown in the title bar and written to the error log.</summary>
internal static class AppInfo
{
    /// <summary>The release version, such as "0.1.0", without the build's commit suffix.</summary>
    public static string Version { get; } = ReadVersion(includeBuild: false);

    /// <summary>The version with the commit it was built from, for logs and bug reports.</summary>
    public static string FullVersion { get; } = ReadVersion(includeBuild: true);

    private static string ReadVersion(bool includeBuild)
    {
        var version = typeof(AppInfo).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()
            ?.InformationalVersion ?? "0.0.0";
        var build = version.IndexOf('+');
        if (build < 0)
            return version;
        // Keep a short commit id: "0.1.0+3708679".
        return includeBuild ? version[..Math.Min(version.Length, build + 8)] : version[..build];
    }
}
