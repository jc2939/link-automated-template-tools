using System.Text.Json;
using System.Text.Json.Serialization;

namespace ProjectLinks.Agent;

/// <summary>
/// Finds and reads the catalog in a project folder. The catalog holds pointers only; the real
/// values stay in the Office files. Used by FolderSyncer.Apply, and by WatchService to know which
/// file names count as relevant.
/// </summary>
public static class CatalogStore
{
    /// <summary>Preferred catalog name (this is what the add-in writes).</summary>
    public const string FileName = ".office-links.json";
    /// <summary>Fallback name: browsers often strip the leading dot when a file is downloaded.</summary>
    public const string FileNameAlt = "office-links.json";
    /// <summary>Both names in lookup order.</summary>
    public static readonly string[] FileNames = [FileName, FileNameAlt];

    // "Web" defaults = camelCase JSON keys map to PascalCase properties automatically
    // ("sourceRelPath" -> SourceRelPath). Comments and trailing commas are tolerated.
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web)
    {
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
    };

    // Output formatting: camelCase keys, indented, and no "label": null noise.
    private static readonly JsonSerializerOptions JsonOut = new(JsonSerializerDefaults.Web)
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };

    /// <summary>
    /// Returns the full path of the catalog in the folder (dotted name preferred), or null if
    /// neither exists.
    /// </summary>
    public static string? ResolvePath(string folder)
    {
        foreach (var name in FileNames)
        {
            var p = System.IO.Path.Combine(folder, name);
            if (File.Exists(p)) return p;
        }
        return null;
    }

    /// <summary>
    /// Reads and parses the catalog. Throws a readable error if there is none, which the watcher
    /// logs when a folder has Excel/Word changes but no catalog yet.
    /// Called at the start of every FolderSyncer.Apply, so edits to the catalog take effect on the next sync.
    /// </summary>
    public static ProjectCatalog Load(string folder)
    {
        var path = ResolvePath(folder)
            ?? throw new InvalidOperationException($"Missing {FileName} (or {FileNameAlt}) in {folder}");
        var catalog = JsonSerializer.Deserialize<ProjectCatalog>(FileIo.ReadAllTextShared(path), Json)
            ?? new ProjectCatalog();
        catalog.Path = path;
        return catalog;
    }

    public static string Save(string folder, string catalogJson)
    {
        var catalog = JsonSerializer.Deserialize<ProjectCatalog>(catalogJson, Json)
            ?? throw new InvalidOperationException("Catalog is empty");
        catalog.Version = 1;

        var path = System.IO.Path.Combine(folder, FileName);
        var temp = path + ".tmp";
        File.WriteAllText(temp, JsonSerializer.Serialize(catalog, JsonOut) + "\n");
        File.Move(temp, path, overwrite: true);
        return path;
    }
}
