using System.Text.Json;
using ProjectLinks.Agent;

namespace ProjectLinks.Agent.Tests.Watching;

public sealed class WatchRegistryTests : IDisposable
{
    private readonly string _tempDirectory = Path.Combine(
        Path.GetTempPath(), "ProjectLinks.Agent.Tests", Guid.NewGuid().ToString("N"));

    private string RegistryPath => Path.Combine(_tempDirectory, "nested", "watched.json");

    [Fact]
    public void Load_WhenFileDoesNotExist_ReturnsEmptyList()
    {
        var registry = new WatchRegistry(RegistryPath);
        Assert.Empty(registry.Load());
    }

    [Fact]
    public void Add_PersistsFolder_AndDoesNotAddDuplicates()
    {
        Directory.CreateDirectory(_tempDirectory);
        var folder = Path.Combine(_tempDirectory, "project");
        Directory.CreateDirectory(folder);
        var registry = new WatchRegistry(RegistryPath);

        registry.Add(folder);
        registry.Add(folder);

        Assert.Equal(new[] { Path.GetFullPath(folder) }, registry.Load());
    }

    [Fact]
    public void Remove_RemovesOnlyTheSpecifiedFolder()
    {
        var first = Path.Combine(_tempDirectory, "first");
        var second = Path.Combine(_tempDirectory, "second");
        var registry = new WatchRegistry(RegistryPath);
        registry.Save([first, second]);

        registry.Remove(first);

        Assert.Equal(new[] { Path.GetFullPath(second) }, registry.Load());
    }

    [Fact]
    public void Clear_EmptiesTheRegistry()
    {
        var registry = new WatchRegistry(RegistryPath);
        registry.Save([Path.Combine(_tempDirectory, "project")]);

        registry.Clear();

        Assert.Empty(registry.Load());
    }

    [Fact]
    public void Load_WhenJsonIsMalformed_ReturnsEmptyList()
    {
        Directory.CreateDirectory(Path.GetDirectoryName(RegistryPath)!);
        File.WriteAllText(RegistryPath, "{ this is not valid JSON");
        var registry = new WatchRegistry(RegistryPath);

        Assert.Empty(registry.Load());
    }

    [Fact]
    public void Load_DeduplicatesFolders()
    {
        var folder = Path.Combine(_tempDirectory, "project");
        Directory.CreateDirectory(Path.GetDirectoryName(RegistryPath)!);
        File.WriteAllText(RegistryPath, JsonSerializer.Serialize(new
        {
            version = 1,
            folders = new[] { folder, folder }
        }));
        var registry = new WatchRegistry(RegistryPath);

        Assert.Single(registry.Load());
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDirectory))
            Directory.Delete(_tempDirectory, recursive: true);
    }
}
