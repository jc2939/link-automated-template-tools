using System.Text;
using System.Text.Json;
using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;

namespace ProjectLinks.Agent.Tests.Watching;

public sealed class WatchRegistryExtraTests : TempFolderTestBase
{
    private string RegistryPath => Path.Combine(Folder, "nested", "watched.json");

    private void WriteRegistryFile(string json, Encoding? encoding = null)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(RegistryPath)!);
        File.WriteAllText(RegistryPath, json, encoding ?? new UTF8Encoding(false));
    }

    // ----- constructor / FilePath -----

    [Fact]
    public void FilePath_IsMadeAbsolute()
    {
        var registry = new WatchRegistry("relative-watched.json");

        Assert.Equal(Path.GetFullPath("relative-watched.json"), registry.FilePath);
    }

    // ----- Load: odd file contents -----

    [Theory]
    [InlineData("[]")]                       // root is an array, not an object
    [InlineData("{}")]                       // no "folders" property
    [InlineData("""{ "folders": "x" }""")]   // "folders" is not an array
    [InlineData("")]                         // empty file
    public void Load_ReturnsEmptyListForUnexpectedShapes(string json)
    {
        WriteRegistryFile(json);

        Assert.Empty(new WatchRegistry(RegistryPath).Load());
    }

    [Fact]
    public void Load_IgnoresEntriesThatAreNotStrings()
    {
        var folder = Path.Combine(Folder, "project");
        WriteRegistryFile(JsonSerializer.Serialize(new { folders = new object?[] { 1, folder, null, new { } } }));

        Assert.Equal(new[] { Path.GetFullPath(folder) }, new WatchRegistry(RegistryPath).Load());
    }

    [Fact]
    public void Load_NormalizesEntries()
    {
        var messy = Path.Combine(Folder, "a", "..", "b") + Path.DirectorySeparatorChar;
        WriteRegistryFile(JsonSerializer.Serialize(new { folders = new[] { messy } }));

        Assert.Equal(new[] { Path.Combine(Folder, "b") }, new WatchRegistry(RegistryPath).Load());
    }

    [Fact]
    public void Load_ReadsAFileThatStartsWithAByteOrderMark()
    {
        var folder = Path.Combine(Folder, "project");
        WriteRegistryFile(
            JsonSerializer.Serialize(new { version = 1, folders = new[] { folder } }),
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));

        Assert.Equal(new[] { Path.GetFullPath(folder) }, new WatchRegistry(RegistryPath).Load());
    }

    // ----- Save / Add / Remove -----

    [Fact]
    public void Save_WritesVersionAndNormalizedDistinctFolders()
    {
        var folder = Path.Combine(Folder, "project");
        var registry = new WatchRegistry(RegistryPath);

        registry.Save([folder, folder + Path.DirectorySeparatorChar]);

        using var doc = JsonDocument.Parse(File.ReadAllText(RegistryPath));
        Assert.Equal(1, doc.RootElement.GetProperty("version").GetInt32());
        var saved = doc.RootElement.GetProperty("folders").EnumerateArray().Select(e => e.GetString()).ToList();
        Assert.Equal(new[] { Path.GetFullPath(folder) }, saved);
    }

    [Fact]
    public void Save_CreatesMissingDirectoriesAndLeavesNoTempFile()
    {
        var registry = new WatchRegistry(RegistryPath);

        registry.Save([Path.Combine(Folder, "project")]);

        Assert.True(File.Exists(RegistryPath));
        Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(RegistryPath)!, "*.tmp"));
    }

    [Fact]
    public void Add_NormalizesTheFolderBeforeStoringIt()
    {
        var registry = new WatchRegistry(RegistryPath);

        registry.Add(Path.Combine(Folder, "a", "..", "project") + Path.DirectorySeparatorChar);

        Assert.Equal(new[] { Path.Combine(Folder, "project") }, registry.Load());
    }

    [Fact]
    public void Add_RecoversFromACorruptRegistryFile()
    {
        WriteRegistryFile("{ this is not valid JSON");
        var folder = Path.Combine(Folder, "project");
        var registry = new WatchRegistry(RegistryPath);

        registry.Add(folder);

        Assert.Equal(new[] { Path.GetFullPath(folder) }, registry.Load());
    }

    [Fact]
    public void Remove_OfAFolderThatIsNotListedChangesNothing()
    {
        var kept = Path.Combine(Folder, "kept");
        var registry = new WatchRegistry(RegistryPath);
        registry.Save([kept]);

        registry.Remove(Path.Combine(Folder, "never-added"));

        Assert.Equal(new[] { Path.GetFullPath(kept) }, registry.Load());
    }

    [Fact]
    public void Remove_MatchesFoldersCaseInsensitivelyOnlyOnWindows()
    {
        var folder = Path.Combine(Folder, "Project");
        var registry = new WatchRegistry(RegistryPath);
        registry.Add(folder);

        registry.Remove(folder.ToUpperInvariant());

        Assert.Equal(OperatingSystem.IsWindows() ? 0 : 1, registry.Load().Count);
    }

    [Fact]
    public void Add_FromManyThreadsLosesNothing()
    {
        var registry = new WatchRegistry(RegistryPath);
        var folders = Enumerable.Range(0, 20).Select(i => Path.Combine(Folder, $"p{i}")).ToList();

        Parallel.ForEach(folders, f => registry.Add(f));

        Assert.Equal(20, registry.Load().Count);
    }
}

public sealed class WatchRegistryDefaultPathTests : TempFolderTestBase
{
    [Fact]
    public void DefaultPath_UsesTheOfficeLinksWatchedVariableWhenSet()
    {
        using var env = new EnvScope(("OFFICE_LINKS_WATCHED", Path.Combine("relative", "w.json")));

        Assert.Equal(Path.GetFullPath(Path.Combine("relative", "w.json")), WatchRegistry.DefaultPath());
    }

    [Fact]
    public void DefaultPath_IgnoresABlankVariableAndUsesLocalAppData()
    {
        using var env = new EnvScope(("OFFICE_LINKS_WATCHED", "   "), ("LOCALAPPDATA", Folder));

        Assert.Equal(
            Path.Combine(Folder, "office-project-links", "watched.json"),
            WatchRegistry.DefaultPath());
    }

    [Fact]
    public void DefaultPath_FallsBackToTheUserProfileWhenLocalAppDataIsMissing()
    {
        using var env = new EnvScope(("OFFICE_LINKS_WATCHED", null), ("LOCALAPPDATA", null));

        var expected = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            "AppData", "Local", "office-project-links", "watched.json");
        Assert.Equal(expected, WatchRegistry.DefaultPath());
    }
}