using System.IO;

namespace DocxLinter.App.Services;

public static class AppPaths
{
    public static string ExeDirectory =>
        (!string.IsNullOrEmpty(Environment.ProcessPath)
            ? Path.GetDirectoryName(Environment.ProcessPath)
            : null)
        ?? AppContext.BaseDirectory;

    public static string ResolveSubPath(params string[] segments)
    {
        var candidate = Path.Combine([ExeDirectory, .. segments]);
        if (File.Exists(candidate) || Directory.Exists(candidate))
            return candidate;
        return Path.Combine([AppContext.BaseDirectory, .. segments]);
    }
}
