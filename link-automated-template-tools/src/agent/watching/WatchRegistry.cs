using System.Text.Json;

namespace ProjectLinks.Agent;

/// <summary>
/// The persistent list of project folders the agent watches, stored as watched.json. This is
/// what lets the agent re-watch the same folders after a restart. Port of watched.js.
/// Used by WatchService (server) and Cli (register / apply --once). Every public method takes a
/// lock because HTTP requests and file-watcher threads can touch it at the same time.
/// </summary>
public sealed class WatchRegistry
{
    private readonly object _gate = new();

    /// <summary>Full path of the watched.json file this registry reads and writes.</summary>
    public string FilePath { get; }

    /// <param name="filePath">Where the registry lives (tests pass a temp file here).</param>
    public WatchRegistry(string filePath) => FilePath = Path.GetFullPath(filePath);

    /// <summary>
    /// Where watched.json lives by default: the OFFICE_LINKS_WATCHED environment variable if set
    /// (tests use this), otherwise %LOCALAPPDATA%\office-project-links\watched.json.
    /// </summary>
    public static string DefaultPath()
    {
        var env = Environment.GetEnvironmentVariable("OFFICE_LINKS_WATCHED");
        if (!string.IsNullOrWhiteSpace(env)) return Path.GetFullPath(env);

        var local = Environment.GetEnvironmentVariable("LOCALAPPDATA");
        if (string.IsNullOrWhiteSpace(local))
            local = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "Local");
        return Path.Combine(local, "office-project-links", "watched.json");
    }

    /// <summary>The watched folders. A missing or corrupt file is treated as an empty list.</summary>
    public List<string> Load()
    {
        lock (_gate) return LoadUnlocked();
    }

    /// <summary>
    /// Does the actual read. Split from <see cref="Load"/> so methods that already hold the lock
    /// (Add, Remove) can call it without trying to lock again.
    /// </summary>
    private List<string> LoadUnlocked()
    {
        try
        {
            if (!File.Exists(FilePath)) return [];
            using var doc = JsonDocument.Parse(FileIo.ReadAllTextShared(FilePath));
            if (!doc.RootElement.TryGetProperty("folders", out var arr) || arr.ValueKind != JsonValueKind.Array)
                return [];
            return arr.EnumerateArray()
                .Where(e => e.ValueKind == JsonValueKind.String)
                .Select(e => Paths.Normalize(e.GetString()!))
                .Distinct(Paths.Comparer)
                .ToList();
        }
        catch
        {
            // Corrupt registry: start fresh rather than crash the agent.
            return [];
        }
    }

    /// <summary>Replaces the saved list with <paramref name="folders"/>.</summary>
    public void Save(IEnumerable<string> folders)
    {
        lock (_gate) SaveUnlocked(folders);
    }

    /// <summary>
    /// Writes the list (deduplicated, normalized) to a temp file and then moves it over the real
    /// one, so a crash mid-write can never leave a half-written watched.json.
    /// </summary>
    private void SaveUnlocked(IEnumerable<string> folders)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
        var payload = new { version = 1, folders = folders.Select(Paths.Normalize).Distinct(Paths.Comparer).ToList() };
        var json = JsonSerializer.Serialize(payload, new JsonSerializerOptions { WriteIndented = true }) + "\n";
        var temp = FilePath + ".tmp";
        File.WriteAllText(temp, json);
        File.Move(temp, FilePath, overwrite: true);
    }

    /// <summary>Adds a folder if it isn't already listed. Called by WatchService.EnsureWatch and Cli "register".</summary>
    public void Add(string folder)
    {
        lock (_gate)
        {
            var list = LoadUnlocked();
            var resolved = Paths.Normalize(folder);
            if (!list.Contains(resolved, Paths.Comparer)) list.Add(resolved);
            SaveUnlocked(list);
        }
    }

    /// <summary>Removes a folder if present. Called when a folder is unwatched or found to be missing.</summary>
    public void Remove(string folder)
    {
        lock (_gate)
        {
            var resolved = Paths.Normalize(folder);
            SaveUnlocked(LoadUnlocked().Where(f => !Paths.Comparer.Equals(f, resolved)));
        }
    }

    /// <summary>Empties the list. Called by the HTTP /clear endpoint.</summary>
    public void Clear() => Save([]);
}
