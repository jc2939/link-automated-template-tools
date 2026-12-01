using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;
using D = ProjectLinks.Agent.Tests.Documents.DocxFixtures;
using Pp = ProjectLinks.Agent.Tests.Documents.PptxFixtures;
using X = ProjectLinks.Agent.Tests.Documents.XlsxFixtures;

namespace ProjectLinks.Agent.Tests.Sync;

public sealed class FolderSyncerTests : TempFolderTestBase
{
    private readonly FolderSyncer _syncer = new();
    private readonly DocxControlReader _docxReader = new();
    private readonly PptxShapeReader _pptxReader = new();

    /// <summary>The project folder. It is a subfolder of the temp folder so tests can place files
    /// OUTSIDE the project to check that path traversal is rejected.</summary>
    private string Project { get; }

    public FolderSyncerTests()
    {
        Project = Path.Combine(Folder, "project");
        Directory.CreateDirectory(Project);
    }

    // ----- fixture helpers -----

    private string InProject(string relPath) => Path.Combine(Project, relPath);

    private string CreateJobInfo(string relPath = "JobInfo.xlsx", string client = "Acme", string total = "1500") =>
        X.Create(
            InProject(relPath),
            sheets: [("Sheet1", new[] { X.Inline("B2", client), X.Number("B3", total) })],
            names: [X.Name("ClientName", "Sheet1!$B$2"), X.Name("Total", "Sheet1!$B$3")]);

    /// <summary>A .docx with one inline control per tag, each holding placeholder text "TBD".</summary>
    private string CreateProposal(string relPath, params string[] tags)
    {
        var full = InProject(relPath);
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        return D.Create(full, tags.Select(t => (DocumentFormat.OpenXml.OpenXmlElement)D.Para(D.InlineControl(t, "TBD"))).ToArray());
    }

    private static object AnchorJson(string id, string rel, string kind, string anchorId) =>
        new { id, label = id, sourceRelPath = rel, sourceKind = kind, anchorId };

    private static object LinkJson(string id, string anchorId, string rel, string tag) =>
        new { id, anchorId, targetRelPath = rel, targetTag = tag };

    private void WriteCatalog(object[] anchors, object[] links) =>
        CatalogStore.Save(Project, JsonSerializer.Serialize(new { anchors, links }));

    /// <summary>Standard catalog: client_name and total from JobInfo.xlsx, linked into Proposal.docx.</summary>
    private void WriteStandardCatalog() => WriteCatalog(
        [
            AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName"),
            AnchorJson("total", "JobInfo.xlsx", "xlsx", "Total"),
        ],
        [
            LinkJson("l1", "client_name", "Proposal.docx", "dlink_client"),
            LinkJson("l2", "total", "Proposal.docx", "dlink_total"),
        ]);

    // ----- IsTransient -----

    [Fact]
    public void IsTransient_TreatsLockedAndHalfSavedFilesAsRetryable()
    {
        Assert.True(FolderSyncer.IsTransient(new UnauthorizedAccessException()));
        Assert.True(FolderSyncer.IsTransient(new InvalidDataException()));
        Assert.True(FolderSyncer.IsTransient(new OpenXmlPackageException("half-saved")));
        Assert.True(FolderSyncer.IsTransient(new IOException("file is in use")));
        Assert.True(FolderSyncer.IsTransient(new FileFormatException("corrupted data")));
    }

    [Fact]
    public void IsTransient_DoesNotRetryMissingFilesOrLogicErrors()
    {
        Assert.False(FolderSyncer.IsTransient(new FileNotFoundException()));
        Assert.False(FolderSyncer.IsTransient(new DirectoryNotFoundException()));
        Assert.False(FolderSyncer.IsTransient(new InvalidOperationException("bad catalog")));
        Assert.False(FolderSyncer.IsTransient(new Exception()));
    }

    // ----- Apply: happy paths -----

    [Fact]
    public void Apply_ReadsAnchorsAndWritesValuesIntoLinkedControls()
    {
        CreateJobInfo(client: "Acme", total: "1500");
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();

        var result = _syncer.Apply(Project);

        Assert.Empty(result.Errors);
        Assert.False(result.Retryable);
        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal(2, result.ControlsUpdated);
        Assert.Equal("Acme", result.Values["client_name"]);
        Assert.Equal("1500", result.Values["total"]);
        Assert.Equal("Acme", _docxReader.Read(InProject("Proposal.docx"), "dlink_client"));
        Assert.Equal("1500", _docxReader.Read(InProject("Proposal.docx"), "dlink_total"));
    }

    [Fact]
    public void Apply_IsIdempotent_SecondRunChangesNothing()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();
        _syncer.Apply(Project);
        var bytesAfterFirstRun = File.ReadAllBytes(InProject("Proposal.docx"));

        var second = _syncer.Apply(Project);

        Assert.Equal(0, second.FilesUpdated);
        Assert.Equal(0, second.ControlsUpdated);
        Assert.Empty(second.Errors);
        Assert.Equal(bytesAfterFirstRun, File.ReadAllBytes(InProject("Proposal.docx")));
    }

    [Fact]
    public void Apply_PicksUpNewSourceValuesOnTheNextRun()
    {
        CreateJobInfo(client: "Acme");
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();
        _syncer.Apply(Project);

        File.Delete(InProject("JobInfo.xlsx"));
        CreateJobInfo(client: "Initech");
        var result = _syncer.Apply(Project);

        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal(1, result.ControlsUpdated);
        Assert.Equal("Initech", _docxReader.Read(InProject("Proposal.docx"), "dlink_client"));
    }

    [Fact]
    public void Apply_OpensEachDestinationOnce_ForSeveralLinksToTheSameFile()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();

        var result = _syncer.Apply(Project);

        Assert.Equal(1, result.FilesUpdated);   // one file...
        Assert.Equal(2, result.ControlsUpdated); // ...two controls
    }

    [Fact]
    public void Apply_UpdatesEveryDestinationFile()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client");
        CreateProposal("Contract.docx", "dlink_client");
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [
                LinkJson("l1", "client_name", "Proposal.docx", "dlink_client"),
                LinkJson("l2", "client_name", "Contract.docx", "dlink_client"),
            ]);

        var result = _syncer.Apply(Project);

        Assert.Equal(2, result.FilesUpdated);
        Assert.Equal(2, result.ControlsUpdated);
        Assert.Equal("Acme", _docxReader.Read(InProject("Contract.docx"), "dlink_client"));
    }

    [Fact]
    public void Apply_SupportsEverySourceKindAndEveryTargetKind()
    {
        CreateJobInfo(client: "From Excel");
        D.Create(InProject("Notes.docx"), D.Para(D.InlineControl("src_word", "From Word")));
        Pp.Create(InProject("Deck.pptx"), [Pp.TextShape("src_shape", "From PowerPoint")]);
        CreateProposal("Proposal.docx", "dlink_excel", "dlink_word", "dlink_ppt");
        Pp.Create(InProject("Summary.pptx"), [Pp.TextShape("dlink_excel", "TBD")]);

        WriteCatalog(
            [
                AnchorJson("a_excel", "JobInfo.xlsx", "xlsx", "ClientName"),
                AnchorJson("a_word", "Notes.docx", "docx", "src_word"),
                AnchorJson("a_ppt", "Deck.pptx", "pptx", "src_shape"),
            ],
            [
                LinkJson("l1", "a_excel", "Proposal.docx", "dlink_excel"),
                LinkJson("l2", "a_word", "Proposal.docx", "dlink_word"),
                LinkJson("l3", "a_ppt", "Proposal.docx", "dlink_ppt"),
                LinkJson("l4", "a_excel", "Summary.pptx", "dlink_excel"),
            ]);

        var result = _syncer.Apply(Project);

        Assert.Empty(result.Errors);
        Assert.Equal(2, result.FilesUpdated);
        Assert.Equal("From Excel", _docxReader.Read(InProject("Proposal.docx"), "dlink_excel"));
        Assert.Equal("From Word", _docxReader.Read(InProject("Proposal.docx"), "dlink_word"));
        Assert.Equal("From PowerPoint", _docxReader.Read(InProject("Proposal.docx"), "dlink_ppt"));
        Assert.Equal("From Excel", _pptxReader.Read(InProject("Summary.pptx"), "dlink_excel"));
    }

    [Fact]
    public void Apply_MatchesSourceKindAndFileExtensionCaseInsensitively()
    {
        CreateJobInfo();
        CreateProposal("Proposal.DOCX", "dlink_client");
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "XLSX", "ClientName")],
            [LinkJson("l1", "client_name", "Proposal.DOCX", "dlink_client")]);

        var result = _syncer.Apply(Project);

        Assert.Empty(result.Errors);
        Assert.Equal(1, result.FilesUpdated);
    }

    [Fact]
    public void Apply_TreatsBackslashAndForwardSlashPathsAsTheSameDestination()
    {
        CreateJobInfo();
        CreateProposal(Path.Combine("sub", "Proposal.docx"), "dlink_client", "dlink_total");
        WriteCatalog(
            [
                AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName"),
                AnchorJson("total", "JobInfo.xlsx", "xlsx", "Total"),
            ],
            [
                LinkJson("l1", "client_name", "sub\\Proposal.docx", "dlink_client"),
                LinkJson("l2", "total", "sub/Proposal.docx", "dlink_total"),
            ]);

        var result = _syncer.Apply(Project);

        Assert.Empty(result.Errors);
        Assert.Equal(1, result.FilesUpdated); // grouped into ONE destination
        Assert.Equal(2, result.ControlsUpdated);
    }

    [Fact]
    public void Apply_LogsWhatItDid()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();
        var messages = new List<string>();

        _syncer.Apply(Project, log: messages.Add);
        _syncer.Apply(Project, log: messages.Add);

        Assert.Contains(messages, m => m.Contains("client_name") && m.Contains("Acme"));
        Assert.Contains(messages, m => m.Contains("Updated 2 control(s) in Proposal.docx"));
        Assert.Contains(messages, m => m.Contains("Proposal.docx already up to date"));
    }

    // ----- Apply: dry run -----

    [Fact]
    public void Apply_DryRun_ReportsChangesButWritesNothing()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();
        var before = File.ReadAllBytes(InProject("Proposal.docx"));
        var messages = new List<string>();

        var result = _syncer.Apply(Project, dryRun: true, log: messages.Add);

        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal(2, result.ControlsUpdated);
        Assert.Contains(messages, m => m.Contains("[dry-run]") && m.Contains("Proposal.docx"));
        Assert.Equal(before, File.ReadAllBytes(InProject("Proposal.docx")));
    }

    [Fact]
    public void Apply_DryRun_CountsUnsupportedTargetTypesAsUpdates()
    {
        // Characterization test: the dry-run branch runs BEFORE the "unsupported target type" check,
        // so a dry run reports an update that a real run would refuse. Probably unintended.
        CreateJobInfo();
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("l1", "client_name", "Target.xlsx", "tag")]);

        var dry = _syncer.Apply(Project, dryRun: true);
        var real = _syncer.Apply(Project);

        Assert.Equal(1, dry.FilesUpdated);
        Assert.Equal(0, real.FilesUpdated);
        Assert.Contains(real.Errors, e => e.Contains("unsupported target type"));
    }

    // ----- Apply: problems are collected, not thrown -----

    [Fact]
    public void Apply_ThrowsWhenThereIsNoCatalog()
    {
        Assert.Throws<InvalidOperationException>(() => _syncer.Apply(Project));
    }

    [Fact]
    public void Apply_RecordsMissingSourceFile_AndKeepsSyncingTheOtherAnchors()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client", "dlink_gone");
        WriteCatalog(
            [
                AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName"),
                AnchorJson("gone", "Missing.xlsx", "xlsx", "Whatever"),
            ],
            [
                LinkJson("l1", "client_name", "Proposal.docx", "dlink_client"),
                LinkJson("l2", "gone", "Proposal.docx", "dlink_gone"),
            ]);

        var result = _syncer.Apply(Project);

        Assert.Contains(result.Errors, e => e.Contains("Source file missing: Missing.xlsx"));
        Assert.Contains(result.Errors, e => e.Contains("l2") && e.Contains("no value for anchor"));
        Assert.False(result.Retryable); // a missing file won't come back by waiting
        Assert.Equal("Acme", _docxReader.Read(InProject("Proposal.docx"), "dlink_client"));
        Assert.Equal("TBD", _docxReader.Read(InProject("Proposal.docx"), "dlink_gone"));
    }

    [Fact]
    public void Apply_RecordsUnsupportedSourceKind()
    {
        CreateJobInfo();
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "csv", "ClientName")],
            []);

        var result = _syncer.Apply(Project);

        var error = Assert.Single(result.Errors);
        Assert.Contains("Unsupported source kind \"csv\"", error);
        Assert.Contains("client_name", error);
    }

    [Fact]
    public void Apply_RecordsLinkToAnUnknownAnchor()
    {
        CreateJobInfo();
        CreateProposal("Proposal.docx", "dlink_client");
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("bad_link", "no_such_anchor", "Proposal.docx", "dlink_client")]);

        var result = _syncer.Apply(Project);

        var error = Assert.Single(result.Errors);
        Assert.Contains("bad_link", error);
        Assert.Contains("unknown anchor \"no_such_anchor\"", error);
        Assert.Equal(0, result.FilesUpdated);
        Assert.Equal("TBD", _docxReader.Read(InProject("Proposal.docx"), "dlink_client"));
    }

    [Fact]
    public void Apply_RecordsAnchorNameThatDoesNotExistInTheSource()
    {
        CreateJobInfo();
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "NoSuchName")],
            []);

        var result = _syncer.Apply(Project);

        Assert.Contains(result.Errors, e => e.Contains("NoSuchName"));
        Assert.Empty(result.Values);
    }

    [Fact]
    public void Apply_SkipsUnsupportedTargetTypesWithAnError()
    {
        CreateJobInfo();
        File.WriteAllText(InProject("Target.txt"), "hello");
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("l1", "client_name", "Target.txt", "tag")]);

        var result = _syncer.Apply(Project);

        Assert.Contains(result.Errors, e => e.Contains("Skipping unsupported target type: Target.txt"));
        Assert.Equal(0, result.FilesUpdated);
        Assert.Equal("hello", File.ReadAllText(InProject("Target.txt")));
    }

    [Fact]
    public void Apply_RecordsMissingDestinationFile_AndDoesNotRetry()
    {
        CreateJobInfo();
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("l1", "client_name", "Missing.docx", "dlink_client")]);

        var result = _syncer.Apply(Project);

        var error = Assert.Single(result.Errors);
        Assert.StartsWith("Missing.docx:", error);
        Assert.False(result.Retryable);
    }

    [Fact]
    public void Apply_FailureInOneDestinationDoesNotStopTheOthers()
    {
        CreateJobInfo();
        CreateProposal("Good.docx", "dlink_client");
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [
                LinkJson("l1", "client_name", "Missing.docx", "dlink_client"),
                LinkJson("l2", "client_name", "Good.docx", "dlink_client"),
            ]);

        var result = _syncer.Apply(Project);

        Assert.Single(result.Errors);
        Assert.Equal(1, result.FilesUpdated);
        Assert.Equal("Acme", _docxReader.Read(InProject("Good.docx"), "dlink_client"));
    }

    [Fact]
    public void Apply_MarksResultRetryableWhenADestinationIsCorrupt()
    {
        // Simulates a file caught mid-save. If the SDK throws an exception type that IsTransient
        // doesn't recognise for garbage bytes, this test will show the gap.
        CreateJobInfo();
        File.WriteAllBytes(InProject("Bad.docx"), [1, 2, 3, 4]);
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("l1", "client_name", "Bad.docx", "dlink_client")]);

        var result = _syncer.Apply(Project);

        Assert.Single(result.Errors);
        Assert.True(result.Retryable);
    }

    [Fact]
    public void Apply_MarksResultRetryableWhenASourceIsCorrupt()
    {
        File.WriteAllBytes(InProject("JobInfo.xlsx"), [1, 2, 3, 4]);
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            []);

        var result = _syncer.Apply(Project);

        Assert.Single(result.Errors);
        Assert.True(result.Retryable);
    }

    // ----- Apply: path safety (assumes Paths.ResolveInside rejects paths that escape the folder) -----

    [Fact]
    public void Apply_DoesNotReadSourceFilesOutsideTheProjectFolder()
    {
        X.Create(
            Path.Combine(Folder, "secret.xlsx"), // sits NEXT TO the project folder
            sheets: [("Sheet1", new[] { X.Inline("B2", "secret") })],
            names: [X.Name("ClientName", "Sheet1!$B$2")]);
        WriteCatalog(
            [AnchorJson("leak", "../secret.xlsx", "xlsx", "ClientName")],
            []);

        var result = _syncer.Apply(Project);

        Assert.NotEmpty(result.Errors);
        Assert.Empty(result.Values);
    }

    [Fact]
    public void Apply_DoesNotWriteDestinationFilesOutsideTheProjectFolder()
    {
        CreateJobInfo();
        var outside = D.Create(Path.Combine(Folder, "outside.docx"), D.Para(D.InlineControl("dlink_client", "TBD")));
        var before = File.ReadAllBytes(outside);
        WriteCatalog(
            [AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName")],
            [LinkJson("l1", "client_name", "../outside.docx", "dlink_client")]);

        var result = _syncer.Apply(Project);

        Assert.NotEmpty(result.Errors);
        Assert.Equal(before, File.ReadAllBytes(outside));
    }

    // ----- ReadValues -----

    [Fact]
    public void ReadValues_ReturnsAnchorValuesWithoutTouchingDestinations()
    {
        CreateJobInfo(client: "Acme", total: "1500");
        CreateProposal("Proposal.docx", "dlink_client", "dlink_total");
        WriteStandardCatalog();
        var before = File.ReadAllBytes(InProject("Proposal.docx"));

        var result = _syncer.ReadValues(Project);

        Assert.Empty(result.Errors);
        Assert.Equal("Acme", result.Values["client_name"]);
        Assert.Equal("1500", result.Values["total"]);
        Assert.Equal(0, result.FilesUpdated);
        Assert.Equal(0, result.ControlsUpdated);
        Assert.Equal(before, File.ReadAllBytes(InProject("Proposal.docx")));
    }

    [Fact]
    public void ReadValues_CollectsErrorsAndKeepsReadingTheRest()
    {
        CreateJobInfo();
        WriteCatalog(
            [
                AnchorJson("gone", "Missing.xlsx", "xlsx", "X"),
                AnchorJson("client_name", "JobInfo.xlsx", "xlsx", "ClientName"),
            ],
            []);

        var result = _syncer.ReadValues(Project);

        Assert.Single(result.Errors);
        Assert.Equal("Acme", result.Values["client_name"]);
        Assert.False(result.Values.ContainsKey("gone"));
    }

    [Fact]
    public void ReadValues_ThrowsWhenThereIsNoCatalog()
    {
        Assert.Throws<InvalidOperationException>(() => _syncer.ReadValues(Project));
    }
}