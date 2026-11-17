using ProjectLinks.Agent;

namespace ProjectLinks.Agent.Tests.Catalog;

public sealed class CatalogStoreTests : IDisposable
{
    private readonly string _folder = Path.Combine(
        Path.GetTempPath(), "ProjectLinks.Agent.Tests", Guid.NewGuid().ToString("N"));

    [Fact]
    public void ResolvePath_PrefersDottedCatalogName()
    {
        Directory.CreateDirectory(_folder);
        var dotted = Path.Combine(_folder, CatalogStore.FileName);
        var alternate = Path.Combine(_folder, CatalogStore.FileNameAlt);
        File.WriteAllText(alternate, "{}");
        File.WriteAllText(dotted, "{}");

        Assert.Equal(dotted, CatalogStore.ResolvePath(_folder));
    }

    [Fact]
    public void ResolvePath_UsesAlternateNameWhenPreferredNameIsMissing()
    {
        Directory.CreateDirectory(_folder);
        var alternate = Path.Combine(_folder, CatalogStore.FileNameAlt);
        File.WriteAllText(alternate, "{}");

        Assert.Equal(alternate, CatalogStore.ResolvePath(_folder));
    }

    [Fact]
    public void ResolvePath_ReturnsNullWhenNoCatalogExists()
    {
        Directory.CreateDirectory(_folder);
        Assert.Null(CatalogStore.ResolvePath(_folder));
    }

    [Fact]
    public void Load_DeserializesCatalogAndRecordsSourcePath()
    {
        Directory.CreateDirectory(_folder);
        var catalogPath = Path.Combine(_folder, CatalogStore.FileName);
        File.WriteAllText(catalogPath, """
            {
              "version": 1,
              "anchors": [
                {
                  "id": "client_name",
                  "label": "Client name",
                  "sourceRelPath": "JobInfo.xlsx",
                  "sourceKind": "xlsx",
                  "anchorId": "ClientName"
                }
              ],
              "links": [
                {
                  "id": "proposal_client",
                  "anchorId": "client_name",
                  "targetRelPath": "Proposal.docx",
                  "targetTag": "dlink_client"
                }
              ]
            }
            """);

        var catalog = CatalogStore.Load(_folder);

        Assert.Equal(catalogPath, catalog.Path);
        var anchor = Assert.Single(catalog.Anchors);
        Assert.Equal("client_name", anchor.Id);
        Assert.Equal("JobInfo.xlsx", anchor.SourceRelPath);
        var link = Assert.Single(catalog.Links);
        Assert.Equal("dlink_client", link.TargetTag);
    }

    [Fact]
    public void Load_ThrowsHelpfulErrorWhenCatalogIsMissing()
    {
        Directory.CreateDirectory(_folder);

        var exception = Assert.Throws<InvalidOperationException>(
            () => CatalogStore.Load(_folder));

        Assert.Contains(CatalogStore.FileName, exception.Message);
        Assert.Contains(CatalogStore.FileNameAlt, exception.Message);
    }

    [Fact]
    public void Save_ForcesVersionOneAndCanBeLoadedAgain()
    {
        Directory.CreateDirectory(_folder);
        const string json = """
            {
              "version": 99,
              "anchors": [
                {
                  "id": "client_name",
                  "sourceRelPath": "JobInfo.xlsx",
                  "sourceKind": "xlsx",
                  "anchorId": "ClientName"
                }
              ],
              "links": []
            }
            """;

        var savedPath = CatalogStore.Save(_folder, json);
        var loaded = CatalogStore.Load(_folder);

        Assert.Equal(Path.Combine(_folder, CatalogStore.FileName), savedPath);
        Assert.Equal(1, loaded.Version);
        Assert.Single(loaded.Anchors);
        Assert.Empty(loaded.Links);
        Assert.DoesNotContain("\"label\": null", File.ReadAllText(savedPath));
    }

    public void Dispose()
    {
        if (Directory.Exists(_folder))
            Directory.Delete(_folder, recursive: true);
    }
}
