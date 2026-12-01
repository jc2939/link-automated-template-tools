using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;

namespace ProjectLinks.Agent.Tests.PathHelpers;

public sealed class PathsTests : TempFolderTestBase
{
    private string Project => Path.Combine(Folder, "project");

    // ----- Comparer / Comparison -----

    [Fact]
    public void Comparer_IsCaseInsensitiveOnlyOnWindows()
    {
        Assert.Equal(OperatingSystem.IsWindows(), Paths.Comparer.Equals("C:\\Jobs", "c:\\jobs"));
        Assert.Equal(OperatingSystem.IsWindows(), string.Equals("Jobs", "jobs", Paths.Comparison));
    }

    // ----- Normalize -----

    [Fact]
    public void Normalize_MakesRelativePathsAbsolute()
    {
        var result = Paths.Normalize("some-relative-folder");

        Assert.True(Path.IsPathRooted(result));
        Assert.Equal(Path.Combine(Directory.GetCurrentDirectory(), "some-relative-folder"), result);
    }

    [Fact]
    public void Normalize_RemovesTrailingSeparator()
    {
        Assert.Equal(Project, Paths.Normalize(Project + Path.DirectorySeparatorChar));
    }

    [Fact]
    public void Normalize_CollapsesDotSegments()
    {
        var messy = Path.Combine(Folder, "a", "..", "project", ".");

        Assert.Equal(Project, Paths.Normalize(messy));
    }

    // ----- ResolveInside: accepted paths -----

    [Fact]
    public void ResolveInside_ReturnsAbsolutePathInsideTheFolder()
    {
        Assert.Equal(Path.Combine(Project, "Report.docx"), Paths.ResolveInside(Project, "Report.docx"));
    }

    [Fact]
    public void ResolveInside_AcceptsNestedPaths()
    {
        Assert.Equal(
            Path.Combine(Project, "sub", "deep", "Report.docx"),
            Paths.ResolveInside(Project, "sub/deep/Report.docx"));
    }

    [Fact]
    public void ResolveInside_AcceptsDotDotThatStaysInsideTheFolder()
    {
        Assert.Equal(
            Path.Combine(Project, "Report.docx"),
            Paths.ResolveInside(Project, "sub/../Report.docx"));
    }

    [Fact]
    public void ResolveInside_ToleratesATrailingSeparatorOnTheFolder()
    {
        Assert.Equal(
            Path.Combine(Project, "Report.docx"),
            Paths.ResolveInside(Project + Path.DirectorySeparatorChar, "Report.docx"));
    }

    [Fact]
    public void ResolveInside_AcceptsAnAbsolutePathThatIsInsideTheFolder()
    {
        var inside = Path.Combine(Project, "Report.docx");

        Assert.Equal(inside, Paths.ResolveInside(Project, inside));
    }

    // ----- ResolveInside: rejected paths -----

    [Theory]
    [InlineData("../outside.docx")]
    [InlineData("sub/../../outside.docx")]
    [InlineData("../../outside.docx")]
    [InlineData("../project-evil/x.docx")] // sibling whose name merely STARTS with the folder name
    public void ResolveInside_RejectsPathsThatEscapeTheFolder(string relative)
    {
        var ex = Assert.Throws<InvalidOperationException>(() => Paths.ResolveInside(Project, relative));

        Assert.Contains("escapes the project folder", ex.Message);
        Assert.Contains(relative, ex.Message);
    }

    [Fact]
    public void ResolveInside_RejectsBackslashTraversalOnWindows()
    {
        if (!OperatingSystem.IsWindows()) return; // on Linux a backslash is an ordinary filename character

        Assert.Throws<InvalidOperationException>(() => Paths.ResolveInside(Project, "..\\..\\other.docx"));
    }

    [Fact]
    public void ResolveInside_RejectsAnAbsolutePathOutsideTheFolder()
    {
        var outside = Path.Combine(Folder, "other.docx"); // next to the project folder, not inside it

        Assert.Throws<InvalidOperationException>(() => Paths.ResolveInside(Project, outside));
    }

    [Theory]
    [InlineData(".")]
    [InlineData("")]
    public void ResolveInside_RejectsThePathOfTheFolderItself(string relative)
    {
        // Characterization: only files strictly INSIDE the folder are allowed.
        Assert.Throws<InvalidOperationException>(() => Paths.ResolveInside(Project, relative));
    }
}