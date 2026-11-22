using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.DocxFixtures;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class DocxControlReaderTests : TempFolderTestBase
{
    private readonly DocxControlReader _reader = new();

    [Fact]
    public void Kind_IsDocx() => Assert.Equal("docx", _reader.Kind);

    [Fact]
    public void Read_ReturnsTextOfInlineControl()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("client", "Acme Corp")));

        Assert.Equal("Acme Corp", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ReturnsTextOfBlockControl()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), BlockControl("summary", "Hello"));

        Assert.Equal("Hello", _reader.Read(path, "summary"));
    }

    [Fact]
    public void Read_ConcatenatesAllRunsInsideTheControl()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControlRuns("client", TextRun("Acme ", bold: true), TextRun("Corp"))));

        Assert.Equal("Acme Corp", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ConcatenatesParagraphsWithoutASeparator()
    {
        // Characterization test: unlike PptxShapeReader (which joins with "\n"),
        // multi-paragraph block controls come back with no separator at all.
        var path = DocxFixtures.Create(PathFor("a.docx"), BlockControl("lines", "One", "Two"));

        Assert.Equal("OneTwo", _reader.Read(path, "lines"));
    }

    [Fact]
    public void Read_ReturnsEmptyStringForEmptyControl()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(EmptyInlineControl("client")));

        Assert.Equal("", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ReturnsFirstControlWhenTagAppearsTwice()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("client", "First")),
            Para(InlineControl("client", "Second")));

        Assert.Equal("First", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_SkipsControlsWithOtherTagsOrNoTag()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl(null, "untagged")),
            Para(InlineControl("other", "other value")),
            Para(InlineControl("client", "Acme")));

        Assert.Equal("Acme", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_FindsControlsInHeaders()
    {
        var path = DocxFixtures.CreateWithHeader(PathFor("a.docx"),
            header: [Para(InlineControl("header_title", "Quarterly Report"))],
            body: Para(InlineControl("client", "Acme")));

        Assert.Equal("Quarterly Report", _reader.Read(path, "header_title"));
    }

    [Fact]
    public void Read_TagMatchingIsCaseSensitive()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(InlineControl("Client", "Acme")));

        Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ThrowsHelpfulErrorWhenTagIsNotFound()
    {
        var path = DocxFixtures.Create(PathFor("report.docx"), Para(InlineControl("client", "Acme")));

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "missing_tag"));

        Assert.Contains("missing_tag", ex.Message);
        Assert.Contains("report.docx", ex.Message);
    }

    [Fact]
    public void Read_ThrowsIOExceptionWhenFileDoesNotExist()
    {
        Assert.ThrowsAny<IOException>(() => _reader.Read(PathFor("nope.docx"), "client"));
    }

    [Fact]
    public void Read_WorksWhileAnotherProcessHasTheFileOpen()
    {
        var path = DocxFixtures.Create(PathFor("open-in-word.docx"), Para(InlineControl("client", "Acme")));

        // Simulates Word holding the document open for editing.
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);

        Assert.Equal("Acme", _reader.Read(path, "client"));
    }
}
