using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.PptxFixtures;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class PptxShapeReaderTests : TempFolderTestBase
{
    private readonly PptxShapeReader _reader = new();

    [Fact]
    public void Kind_IsPptx() => Assert.Equal("pptx", _reader.Kind);

    [Fact]
    public void Read_ReturnsTextOfNamedShape()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("client", "Acme Corp")]);

        Assert.Equal("Acme Corp", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_JoinsParagraphsWithNewlines()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("address", "1 Main St", "Rochester, NY")]);

        Assert.Equal("1 Main St\nRochester, NY", _reader.Read(path, "address"));
    }

    [Fact]
    public void Read_FindsShapeOnAnySlide()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [TextShape("other", "x")],
            [TextShape("client", "On slide two")]);

        Assert.Equal("On slide two", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_FindsShapeInsideAGroup()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [Group(TextShape("client", "Grouped"))]);

        Assert.Equal("Grouped", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ReturnsFirstShapeWhenNameIsUsedTwice()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [TextShape("client", "First")],
            [TextShape("client", "Second")]);

        Assert.Equal("First", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ReturnsEmptyStringForShapeWithoutTextBody()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [NoTextShape("client")]);

        Assert.Equal("", _reader.Read(path, "client"));
    }

    [Fact]
    public void Read_ThrowsHelpfulErrorWhenShapeIsNotFound()
    {
        var path = PptxFixtures.Create(PathFor("deck.pptx"), [TextShape("client", "x")]);

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "missing"));

        Assert.Contains("missing", ex.Message);
        Assert.Contains("deck.pptx", ex.Message);
    }

    [Fact]
    public void Read_WorksWhileAnotherProcessHasTheFileOpen()
    {
        var path = PptxFixtures.Create(PathFor("open.pptx"), [TextShape("client", "Acme")]);
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);

        Assert.Equal("Acme", _reader.Read(path, "client"));
    }
}
