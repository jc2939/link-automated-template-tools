using DocumentFormat.OpenXml.Packaging;
using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.PptxFixtures;
using A = DocumentFormat.OpenXml.Drawing;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class PptxShapeWriterTests : TempFolderTestBase
{
    private readonly PptxShapeWriter _writer = new();
    private readonly PptxShapeReader _reader = new();

    private static Dictionary<string, string> Values(params (string Name, string Value)[] pairs) =>
        pairs.ToDictionary(p => p.Name, p => p.Value);

    [Fact]
    public void Extension_IsPptx() => Assert.Equal(".pptx", _writer.Extension);

    [Fact]
    public void UpdateControls_ReplacesTextOfNamedShape_AndLeavesOthersAlone()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [TextShape("dlink_client", "Old"), TextShape("dlink_total", "100")]);

        var changed = _writer.UpdateControls(path, Values(("dlink_client", "Acme")));

        Assert.Equal(1, changed);
        Assert.Equal("Acme", _reader.Read(path, "dlink_client"));
        Assert.Equal("100", _reader.Read(path, "dlink_total"));
    }

    [Fact]
    public void UpdateControls_UpdatesSameNamedShapeOnEverySlide()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [TextShape("dlink_client", "Old")],
            [TextShape("dlink_client", "Older")]);

        Assert.Equal(2, _writer.UpdateControls(path, Values(("dlink_client", "Acme"))));
    }

    [Fact]
    public void UpdateControls_SplitsNewlinesIntoParagraphs()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("addr", "Old")]);

        _writer.UpdateControls(path, Values(("addr", "1 Main St\r\nRochester, NY\rUSA")));

        Assert.Equal("1 Main St\nRochester, NY\nUSA", _reader.Read(path, "addr"));
    }

    [Fact]
    public void UpdateControls_CarriesParagraphAndRunFormattingToEveryNewLine()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [StyledShape("s", "Old")]);

        _writer.UpdateControls(path, Values(("s", "Line one\nLine two")));

        using var doc = PresentationDocument.Open(path, false);
        var paragraphs = PptxShapes.Shapes(doc).Single().TextBody!.Elements<A.Paragraph>().ToList();

        Assert.Equal(2, paragraphs.Count);
        foreach (var p in paragraphs)
        {
            Assert.Equal(A.TextAlignmentTypeValues.Center, p.GetFirstChild<A.ParagraphProperties>()?.Alignment?.Value);
            var runProps = p.Descendants<A.Run>().Single().RunProperties;
            Assert.True(runProps?.Bold?.Value);
            Assert.Equal(2400, runProps?.FontSize?.Value);
        }
    }

    [Fact]
    public void UpdateControls_ReturnsZeroAndLeavesFileByteIdenticalWhenValueIsUnchanged()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("client", "Acme")]);
        var before = File.ReadAllBytes(path);

        var changed = _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Equal(0, changed);
        Assert.Equal(before, File.ReadAllBytes(path)); // no write => no watcher event => no sync loop
    }

    [Fact]
    public void UpdateControls_ReturnsZeroWhenNoShapeNameMatches()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("client", "Acme")]);
        var before = File.ReadAllBytes(path);

        Assert.Equal(0, _writer.UpdateControls(path, Values(("other", "x"))));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void UpdateControls_SkipsShapesWithoutATextBody()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [NoTextShape("picture")]);

        Assert.Equal(0, _writer.UpdateControls(path, Values(("picture", "x"))));
    }

    [Fact]
    public void UpdateControls_UpdatesShapesNestedInGroups()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [Group(TextShape("client", "Old"))]);

        Assert.Equal(1, _writer.UpdateControls(path, Values(("client", "Acme"))));
        Assert.Equal("Acme", _reader.Read(path, "client"));
    }

    [Fact]
    public void UpdateControls_CanClearAShapeToEmptyText()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("client", "Acme")]);

        Assert.Equal(1, _writer.UpdateControls(path, Values(("client", ""))));
        Assert.Equal("", _reader.Read(path, "client"));
    }

    [Fact]
    public void UpdateControls_LeavesNoTempFileBehind()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("client", "Old")]);

        _writer.UpdateControls(path, Values(("client", "Acme")));

        Assert.Empty(Directory.GetFiles(Folder, "*.tmp"));
    }

    [Fact]
    public void UpdateControls_ThrowsIOExceptionWhenFileDoesNotExist()
    {
        Assert.ThrowsAny<IOException>(
            () => _writer.UpdateControls(PathFor("nope.pptx"), Values(("client", "x"))));
    }
}
