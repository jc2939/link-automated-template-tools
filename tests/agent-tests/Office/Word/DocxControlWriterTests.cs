using DocumentFormat.OpenXml.Packaging;
using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.DocxFixtures;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class DocxControlWriterTests : TempFolderTestBase
{
    private readonly DocxControlWriter _writer = new();
    private readonly DocxControlReader _reader = new();

    private static Dictionary<string, string> Values(params (string Tag, string Value)[] pairs) =>
        pairs.ToDictionary(p => p.Tag, p => p.Value);

    [Fact]
    public void Extension_IsDocx() => Assert.Equal(".docx", _writer.Extension);

    [Fact]
    public void UpdateControls_ReplacesInlineText_AndOnlyTouchesMatchingTags()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("client", "Old")),
            Para(InlineControl("total", "100")));

        var changed = _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Equal(1, changed);
        Assert.Equal("Acme", _reader.Read(path, "client"));
        Assert.Equal("100", _reader.Read(path, "total"));
    }

    [Fact]
    public void UpdateControls_ReplacesBlockControlText()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), BlockControl("summary", "Old"));

        Assert.Equal(1, _writer.UpdateControls(path, Values(("summary", "New"))));
        Assert.Equal("New", _reader.Read(path, "summary"));
    }

    [Theory]
    [InlineData("")]
    [InlineData("  padded  ")]
    [InlineData("Smith & Sons <Ltd>")]
    [InlineData("12,345.67")]
    public void UpdateControls_RoundTripsAwkwardValues(string value)
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(InlineControl("v", "something else")));

        _writer.UpdateControls(path, Values(("v", value)));

        Assert.Equal(value, _reader.Read(path, "v"));
    }

    [Fact]
    public void UpdateControls_ReturnsZeroAndLeavesFileByteIdenticalWhenNothingChanged()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(InlineControl("client", "Acme")));
        var before = File.ReadAllBytes(path);

        var changed = _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Equal(0, changed);
        Assert.Equal(before, File.ReadAllBytes(path)); // no write => no watcher event => no sync loop
    }

    [Fact]
    public void UpdateControls_ReturnsZeroWhenNoTagMatches()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl(null, "untagged")),
            Para(InlineControl("client", "Acme")));
        var before = File.ReadAllBytes(path);

        Assert.Equal(0, _writer.UpdateControls(path, Values(("unknown", "x"))));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void UpdateControls_UpdatesEveryControlSharingATag()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("client", "Old")),
            Para(InlineControl("client", "Old too")));

        Assert.Equal(2, _writer.UpdateControls(path, Values(("client", "Acme"))));
    }

    [Fact]
    public void UpdateControls_UpdatesControlsInHeaders()
    {
        var path = DocxFixtures.CreateWithHeader(PathFor("a.docx"),
            header: [Para(InlineControl("title", "Old"))],
            body: Para(InlineControl("client", "Acme")));

        Assert.Equal(1, _writer.UpdateControls(path, Values(("title", "New Title"))));
        Assert.Equal("New Title", _reader.Read(path, "title"));
    }

    [Fact]
    public void UpdateControls_KeepsFormattingOfTheFirstRun()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControlRuns("client", TextRun("Old", bold: true))));

        _writer.UpdateControls(path, Values(("client", "Acme")));

        using var doc = WordprocessingDocument.Open(path, false);
        var run = DocxControls.Controls(doc).Single().Descendants<W.Run>().Single();
        Assert.NotNull(run.RunProperties?.Bold);
    }

    [Fact]
    public void UpdateControls_CollapsesMultipleTextNodesIntoTheFirst()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControlRuns("client", TextRun("Acme "), TextRun("Corp"))));

        _writer.UpdateControls(path, Values(("client", "Initech")));

        using var doc = WordprocessingDocument.Open(path, false);
        var texts = DocxControls.Controls(doc).Single().Descendants<W.Text>().ToList();
        Assert.Equal("Initech", Assert.Single(texts).Text);
    }

    [Fact]
    public void UpdateControls_FillsEmptyInlineControlWithANewRun()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(EmptyInlineControl("client")));

        Assert.Equal(1, _writer.UpdateControls(path, Values(("client", "Acme"))));
        Assert.Equal("Acme", _reader.Read(path, "client"));
    }

    [Fact]
    public void UpdateControls_FillsEmptyBlockControlWithANewParagraph()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), EmptyBlockControl("summary"));

        Assert.Equal(1, _writer.UpdateControls(path, Values(("summary", "Hello"))));

        using var doc = WordprocessingDocument.Open(path, false);
        var control = DocxControls.Controls(doc).Single();
        Assert.Single(control.Descendants<W.Paragraph>());
        Assert.Equal("Hello", DocxControls.TextOf(control));
    }

    [Fact]
    public void UpdateControls_ClearsPlaceholderFlagAndStyle()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(PlaceholderControl("client", "Click to enter client")));

        var changed = _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Equal(1, changed);
        using var doc = WordprocessingDocument.Open(path, false);
        var control = DocxControls.Controls(doc).Single();
        Assert.Null(control.GetFirstChild<W.SdtProperties>()!.GetFirstChild<W.ShowingPlaceholder>());
        Assert.DoesNotContain(control.Descendants<W.RunStyle>(), s => s.Val?.Value == "PlaceholderText");
    }

    [Fact]
    public void UpdateControls_StillWritesWhenValueEqualsPlaceholderText()
    {
        // The text matches, but the control is flagged as showing a placeholder, so it must be
        // converted into real content.
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(PlaceholderControl("client", "Acme")));

        Assert.Equal(1, _writer.UpdateControls(path, Values(("client", "Acme"))));

        // And a second run is now a no-op.
        Assert.Equal(0, _writer.UpdateControls(path, Values(("client", "Acme"))));
    }

    [Fact]
    public void UpdateControls_SkipsTableCellControlsThatHaveNoText()
    {
        var cell = new W.SdtCell(Props("cell"), new W.SdtContentCell(new W.TableCell(new W.Paragraph())));
        var path = DocxFixtures.Create(PathFor("a.docx"), new W.Table(new W.TableRow(cell)));

        Assert.Equal(0, _writer.UpdateControls(path, Values(("cell", "x"))));
    }

    [Fact]
    public void UpdateControls_LeavesNoTempFileBehind()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(InlineControl("client", "Old")));

        _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Empty(Directory.GetFiles(Folder, "*.tmp"));
    }

    [Fact]
    public void UpdateControls_ThrowsIOExceptionWhenFileDoesNotExist()
    {
        Assert.ThrowsAny<IOException>(
            () => _writer.UpdateControls(PathFor("nope.docx"), Values(("client", "x"))));
    }
}
