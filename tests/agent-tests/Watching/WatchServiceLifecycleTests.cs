using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;
using D = ProjectLinks.Agent.Tests.Documents.DocxFixtures;

namespace ProjectLinks.Agent.Tests.Watching;

public sealed class WatchServiceLifecycleTests : TempFolderTestBase
{
    private readonly List<WatchService> _services = [];

    private string Project => Path.Combine(Folder, "project");
    private string RegistryFile => Path.Combine(Folder, "registry", "watched.json");

    private WatchRegistry NewRegistry() => new(RegistryFile);

    private WatchService NewService(WatchRegistry registry)
    {
        var service = new WatchService(registry, new FolderSyncer());
        _services.Add(service);
        return service;
    }

    /// <summary>Stop watchers before the temp folder is deleted.</summary>
    public override void Dispose()
    {
        foreach (var s in _services) s.Dispose();
        base.Dispose();
    }

    // ----- construction -----

    [Fact]
    public void RegistryPath_ExposesTheRegistryFile()
    {
        var registry = NewRegistry();

        Assert.Equal(registry.FilePath, NewService(registry).RegistryPath);
    }

    [Fact]
    public void Constructor_RewatchesSavedFolders_AndDropsMissingOnes()
    {
        var missing = Path.Combine(Folder, "missing");
        Directory.CreateDirectory(Project);
        var registry = NewRegistry();
        registry.Save([Project, missing]);

        var service = NewService(registry);

        Assert.Equal(new[] { Paths.Normalize(Project) }, service.List());
        Assert.Equal(new[] { Paths.Normalize(Project) }, registry.Load());
    }

    // ----- EnsureWatch -----

    [Fact]
    public void EnsureWatch_ReturnsTheNormalizedPath_RegistersIt_AndIsIdempotent()
    {
        Directory.CreateDirectory(Project);
        var registry = NewRegistry();
        var service = NewService(registry);

        var first = service.EnsureWatch(Project + Path.DirectorySeparatorChar, applyNow: false);
        var second = service.EnsureWatch(Project, applyNow: false);

        Assert.Equal(Paths.Normalize(Project), first);
        Assert.Equal(first, second);
        Assert.Single(service.List());
        Assert.Single(registry.Load());
    }

    [Fact]
    public void EnsureWatch_ThrowsWhenTheFolderDoesNotExist()
    {
        var service = NewService(NewRegistry());

        var ex = Assert.Throws<InvalidOperationException>(
            () => service.EnsureWatch(Path.Combine(Folder, "missing"), applyNow: false));

        Assert.Contains("Folder does not exist", ex.Message);
        Assert.Empty(service.List());
    }

    // ----- Unwatch / ClearAll / Dispose -----

    [Fact]
    public void Unwatch_StopsWatchingAndRemovesTheFolderFromTheRegistry()
    {
        Directory.CreateDirectory(Project);
        var registry = NewRegistry();
        var service = NewService(registry);
        service.EnsureWatch(Project, applyNow: false);

        var result = service.Unwatch(Project);

        Assert.Equal(Paths.Normalize(Project), result);
        Assert.Empty(service.List());
        Assert.Empty(registry.Load());
    }

    [Fact]
    public void Unwatch_OfAFolderThatWasNeverWatchedDoesNotThrow()
    {
        var service = NewService(NewRegistry());

        Assert.Equal(Paths.Normalize(Project), service.Unwatch(Project));
    }

    [Fact]
    public void ClearAll_StopsEveryWatcherAndEmptiesTheRegistry()
    {
        var other = Path.Combine(Folder, "other");
        Directory.CreateDirectory(Project);
        Directory.CreateDirectory(other);
        var registry = NewRegistry();
        var service = NewService(registry);
        service.EnsureWatch(Project, applyNow: false);
        service.EnsureWatch(other, applyNow: false);

        service.ClearAll();

        Assert.Empty(service.List());
        Assert.Empty(registry.Load());
    }

    [Fact]
    public void Dispose_StopsAllWatchers_AndCanBeCalledTwice()
    {
        Directory.CreateDirectory(Project);
        var service = NewService(NewRegistry());
        service.EnsureWatch(Project, applyNow: true);

        service.Dispose();
        service.Dispose();

        Assert.Empty(service.List());
    }

    // ----- PruneMissing -----

    [Fact]
    public void PruneMissing_DropsRegistryEntriesWhoseFolderIsGone()
    {
        var existing = Path.Combine(Folder, "existing");
        var missing = Path.Combine(Folder, "missing");
        Directory.CreateDirectory(existing);
        var registry = NewRegistry();
        var service = NewService(registry); // starts with an empty registry
        registry.Save([existing, missing]);  // entries that never had an active watcher

        var removed = service.PruneMissing();

        Assert.Equal(new[] { Paths.Normalize(missing) }, removed);
        Assert.Equal(new[] { Paths.Normalize(existing) }, registry.Load());
    }

    [Fact]
    public void PruneMissing_ReturnsNothingWhenEveryFolderExists()
    {
        Directory.CreateDirectory(Project);
        var service = NewService(NewRegistry());
        service.EnsureWatch(Project, applyNow: false);

        Assert.Empty(service.PruneMissing());
        Assert.Single(service.List());
    }

    // ----- RunApplyAsync -----

    [Fact]
    public async Task RunApplyAsync_SyncsTheFolderAndReturnsTheResult()
    {
        ProjectFixtures.CreateStandardProject(Project);
        var service = NewService(NewRegistry());

        var result = await service.RunApplyAsync(Project);

        Assert.Empty(result.Errors);
        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal("Acme", ProjectFixtures.ProposalClient(Project));
    }

    [Fact]
    public async Task RunApplyAsync_ReportsAMissingCatalogAsAnErrorWithoutRetrying()
    {
        Directory.CreateDirectory(Project);
        var service = NewService(NewRegistry());

        var result = await service.RunApplyAsync(Project);

        Assert.Contains(result.Errors, e => e.Contains("Missing"));
        Assert.False(result.Retryable);
    }

    [Fact]
    public async Task RunApplyAsync_RetriesATransientFailureUntilTheFileIsReadable()
    {
        // Needs FolderSyncer.IsTransient to recognise a corrupt package (FileFormatException).
        ProjectFixtures.CreateStandardProject(Project);
        var proposal = Path.Combine(Project, "Proposal.docx");
        File.WriteAllBytes(proposal, [1, 2, 3, 4]); // "caught mid-save"
        var service = NewService(NewRegistry());

        // The first attempt runs synchronously inside this call and fails; the retry is 1.5 s later.
        var pending = service.RunApplyAsync(Project);
        D.Create(proposal, D.Para(D.InlineControl("dlink_client", "TBD"))); // the save finishes
        var result = await pending;

        Assert.Empty(result.Errors);
        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal("Acme", ProjectFixtures.ProposalClient(Project));
    }

    // ----- real file watching (timing-based; generous timeouts) -----

    [Fact]
    public void EnsureWatch_WithApplyNow_SyncsAfterTheDebounceDelay()
    {
        ProjectFixtures.CreateStandardProject(Project, "Acme");
        var service = NewService(NewRegistry());

        service.EnsureWatch(Project, applyNow: true);

        Assert.True(Wait.Until(() => ProjectFixtures.ProposalClient(Project) == "Acme"));
    }

    [Fact]
    public void ChangingASourceFile_TriggersASync()
    {
        ProjectFixtures.CreateStandardProject(Project, "Acme");
        var service = NewService(NewRegistry());
        service.EnsureWatch(Project, applyNow: false);
        Assert.Equal("TBD", ProjectFixtures.ProposalClient(Project)); // nothing synced yet

        File.Delete(Path.Combine(Project, "JobInfo.xlsx"));
        XlsxFixtures.Create(
            Path.Combine(Project, "JobInfo.xlsx"),
            sheets: [("Sheet1", new[] { XlsxFixtures.Inline("B2", "Initech") })],
            names: [XlsxFixtures.Name("ClientName", "Sheet1!$B$2")]);

        Assert.True(Wait.Until(() => ProjectFixtures.ProposalClient(Project) == "Initech"));
    }

    [Fact]
    public void ChangingAnIrrelevantFile_DoesNotTriggerASync()
    {
        ProjectFixtures.CreateStandardProject(Project, "Acme");
        var service = NewService(NewRegistry());
        service.EnsureWatch(Project, applyNow: false);

        File.WriteAllText(Path.Combine(Project, "notes.txt"), "irrelevant");
        Thread.Sleep(1500); // longer than the 600 ms debounce

        Assert.Equal("TBD", ProjectFixtures.ProposalClient(Project));
    }
}