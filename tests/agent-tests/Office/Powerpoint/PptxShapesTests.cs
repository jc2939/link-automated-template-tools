using DocumentFormat.OpenXml.Packaging;
using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.PptxFixtures;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class PptxShapesTests : TempFolderTestBase
{
    [Fact]
    public void Shapes_ReturnsShapesFromEverySlide()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [TextShape("one", "1"), TextShape("two", "2")],
            [TextShape("three", "3")]);

        using var doc = PresentationDocument.Open(path, false);
        var names = PptxShapes.Shapes(doc).Select(PptxShapes.NameOf).ToList();

        Assert.Equal(new[] { "one", "two", "three" }, names);
    }

    [Fact]
    public void Shapes_IncludesShapesNestedInGroups()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"),
            [Group(TextShape("inner", "x")), TextShape("outer", "y")]);

        using var doc = PresentationDocument.Open(path, false);
        var names = PptxShapes.Shapes(doc).Select(PptxShapes.NameOf).ToList();

        Assert.Contains("inner", names);
        Assert.Contains("outer", names);
    }

    [Fact]
    public void Shapes_ReturnsNothingForAPresentationWithNoSlides()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"));

        using var doc = PresentationDocument.Open(path, false);
        Assert.Empty(PptxShapes.Shapes(doc));
    }

    [Fact]
    public void Shapes_ThrowsWhenPresentationPartIsMissing()
    {
        using var ms = new MemoryStream();
        using var doc = PresentationDocument.Create(ms, DocumentFormat.OpenXml.PresentationDocumentType.Presentation);

        Assert.Throws<InvalidOperationException>(() => PptxShapes.Shapes(doc).ToList());
    }

    [Fact]
    public void NameOf_ReturnsTheShapeName()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("dlink_client", "x")]);

        using var doc = PresentationDocument.Open(path, false);
        Assert.Equal("dlink_client", PptxShapes.NameOf(PptxShapes.Shapes(doc).Single()));
    }

    [Fact]
    public void TextOf_JoinsParagraphsWithNewlines()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [TextShape("s", "Line one", "Line two", "Line three")]);

        using var doc = PresentationDocument.Open(path, false);
        Assert.Equal("Line one\nLine two\nLine three", PptxShapes.TextOf(PptxShapes.Shapes(doc).Single()));
    }

    [Fact]
    public void TextOf_ConcatenatesRunsWithinOneParagraph()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [RunsShape("s", "Acme ", "Corp")]);

        using var doc = PresentationDocument.Open(path, false);
        Assert.Equal("Acme Corp", PptxShapes.TextOf(PptxShapes.Shapes(doc).Single()));
    }

    [Fact]
    public void TextOf_ReturnsEmptyStringWhenShapeHasNoTextBody()
    {
        var path = PptxFixtures.Create(PathFor("a.pptx"), [NoTextShape("picture")]);

        using var doc = PresentationDocument.Open(path, false);
        Assert.Equal("", PptxShapes.TextOf(PptxShapes.Shapes(doc).Single()));
    }
}
