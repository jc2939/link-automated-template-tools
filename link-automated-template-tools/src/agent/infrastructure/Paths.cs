namespace ProjectLinks.Agent;

/// <summary>
/// Path helpers used everywhere folders and files are compared or resolved.
/// </summary>
public static class Paths
{
    /// <summary>
    /// Equality comparer for paths. Windows paths are case-insensitive, so "C:\Jobs" and
    /// "c:\jobs" must count as the same folder. Pass this to every Dictionary/HashSet/Distinct
    /// keyed by a path.
    /// </summary>
    public static readonly StringComparer Comparer =
        OperatingSystem.IsWindows() ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;

    /// <summary>Same rule as <see cref="Comparer"/>, for APIs that take a StringComparison (StartsWith etc.).</summary>
    public static readonly StringComparison Comparison =
        OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    /// <summary>
    /// Turns any path into an absolute path with no trailing separator (the equivalent of Node's
    /// path.resolve). Called on every folder that enters the system (HTTP requests, CLI flags,
    /// registry file) so the same folder always has the same string form.
    /// </summary>
    public static string Normalize(string path) =>
        Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));

    /// <summary>
    /// Joins a catalog-relative path (e.g. "Report.docx") onto the project folder and returns
    /// the absolute path, but throws if the result would land outside the folder
    /// (e.g. "..\..\other.docx" or an absolute path). Called by FolderSyncer for every source
    /// and target file named in a catalog, so a catalog can't make the agent touch other files.
    /// </summary>
    public static string ResolveInside(string folder, string relative)
    {
        var root = Normalize(folder);
        var full = Path.GetFullPath(Path.Combine(root, relative));
        var prefix = root + Path.DirectorySeparatorChar;
        if (!full.StartsWith(prefix, Comparison))
            throw new InvalidOperationException($"Path escapes the project folder: {relative}");
        return full;
    }
}
