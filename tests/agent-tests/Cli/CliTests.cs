using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;

namespace ProjectLinks.Agent.Tests.Commands;

public sealed class CliTests : TempFolderTestBase
{
    private string Project => Path.Combine(Folder, "project");
    private string RegistryFile => Path.Combine(Folder, "registry", "watched.json");

    private static async Task<(int Code, string Out, string Err)> Run(params string[] args)
    {
        using var capture = new ConsoleCapture();
        var code = await Cli.RunAsync(args);
        return (code, capture.Out, capture.Err);
    }

    // ----- help / usage -----

    [Theory]
    [InlineData("help")]
    [InlineData("--help")]
    [InlineData("-h")]
    [InlineData("apply", "--help")]
    public async Task Help_PrintsUsageAndExitsZero(params string[] args)
    {
        var (code, output, _) = await Run(args);

        Assert.Equal(0, code);
        Assert.Contains("Usage:", output);
    }

    [Fact]
    public async Task UnknownCommand_PrintsUsageAndExitsOne()
    {
        var (code, output, _) = await Run("bogus");

        Assert.Equal(1, code);
        Assert.Contains("Usage:", output);
    }

    // ----- apply -----

    [Fact]
    public async Task Apply_WithoutFolderOrOnce_PrintsUsageAndExitsOne()
    {
        var (code, output, _) = await Run("apply");

        Assert.Equal(1, code);
        Assert.Contains("Usage:", output);
    }

    [Fact]
    public async Task Apply_FolderFlagWithoutAValue_PrintsUsageAndExitsOne()
    {
        var (code, output, _) = await Run("apply", "--folder");

        Assert.Equal(1, code);
        Assert.Contains("Usage:", output);
    }

    [Fact]
    public async Task Apply_SyncsTheFolderAndReportsTotals()
    {
        ProjectFixtures.CreateStandardProject(Project, client: "Acme");

        var (code, output, _) = await Run("apply", "--folder", Project);

        Assert.Equal(0, code);
        Assert.Contains("Updated 1 control(s) in Proposal.docx", output);
        Assert.Contains("Done. Files touched: 1. Controls updated: 1.", output);
        Assert.DoesNotContain("Warnings/errors", output);
        Assert.Equal("Acme", ProjectFixtures.ProposalClient(Project));
    }

    [Fact]
    public async Task Apply_AcceptsTheShortFolderFlagAndAnyCommandCasing()
    {
        ProjectFixtures.CreateStandardProject(Project);

        var (code, _, _) = await Run("APPLY", "-f", Project);

        Assert.Equal(0, code);
        Assert.Equal("Acme", ProjectFixtures.ProposalClient(Project));
    }

    [Fact]
    public async Task Apply_DryRun_ReportsButDoesNotWrite()
    {
        ProjectFixtures.CreateStandardProject(Project);

        var (code, output, _) = await Run("apply", "--folder", Project, "--dry-run");

        Assert.Equal(0, code);
        Assert.Contains("[dry-run]", output);
        Assert.Equal("TBD", ProjectFixtures.ProposalClient(Project));
    }

    [Fact]
    public async Task Apply_ExitsTwoWhenTheSyncFinishedWithErrors()
    {
        ProjectFixtures.CreateStandardProject(Project);
        File.Delete(Path.Combine(Project, "JobInfo.xlsx")); // source goes missing

        var (code, output, _) = await Run("apply", "--folder", Project);

        Assert.Equal(2, code);
        Assert.Contains("Warnings/errors:", output);
    }

    [Fact]
    public async Task Apply_ExitsOneAndPrintsTheMessageWhenThereIsNoCatalog()
    {
        Directory.CreateDirectory(Project);

        var (code, _, error) = await Run("apply", "--folder", Project);

        Assert.Equal(1, code);
        Assert.Contains("Missing", error);
    }

    [Fact]
    public async Task Apply_Once_SyncsEveryFolderInTheRegistry()
    {
        var a = Path.Combine(Folder, "a");
        var b = Path.Combine(Folder, "b");
        ProjectFixtures.CreateStandardProject(a, "Alpha");
        ProjectFixtures.CreateStandardProject(b, "Beta");
        new WatchRegistry(RegistryFile).Save([a, b]);

        var (code, output, _) = await Run("apply", "--once", "--registry", RegistryFile);

        Assert.Equal(0, code);
        Assert.Contains("Files touched: 2. Controls updated: 2.", output);
        Assert.Equal("Alpha", ProjectFixtures.ProposalClient(a));
        Assert.Equal("Beta", ProjectFixtures.ProposalClient(b));
    }

    [Fact]
    public async Task Apply_Once_WithAnEmptyRegistryDoesNothingAndSucceeds()
    {
        var (code, output, _) = await Run("apply", "--once", "--registry", RegistryFile);

        Assert.Equal(0, code);
        Assert.Contains("Files touched: 0. Controls updated: 0.", output);
    }

    // ----- register -----

    [Fact]
    public async Task Register_AddsTheFolderToTheRegistry()
    {
        Directory.CreateDirectory(Project);

        var (code, output, _) = await Run("register", "--folder", Project, "--registry", RegistryFile);

        Assert.Equal(0, code);
        Assert.Contains("Enabled auto-update for:", output);
        Assert.Contains(RegistryFile, output);
        Assert.Equal(new[] { Paths.Normalize(Project) }, new WatchRegistry(RegistryFile).Load());
    }

    [Fact]
    public async Task Register_TwiceDoesNotDuplicateTheFolder()
    {
        Directory.CreateDirectory(Project);

        await Run("register", "--folder", Project, "--registry", RegistryFile);
        await Run("register", "--folder", Project, "--registry", RegistryFile);

        Assert.Single(new WatchRegistry(RegistryFile).Load());
    }

    [Fact]
    public async Task Register_ExitsOneWhenTheFolderDoesNotExist()
    {
        var (code, _, error) = await Run("register", "--folder", Project, "--registry", RegistryFile);

        Assert.Equal(1, code);
        Assert.Contains("Folder does not exist", error);
        Assert.False(File.Exists(RegistryFile));
    }

    [Fact]
    public async Task Register_WithoutFolder_PrintsUsageAndExitsOne()
    {
        var (code, output, _) = await Run("register", "--registry", RegistryFile);

        Assert.Equal(1, code);
        Assert.Contains("Usage:", output);
    }
}