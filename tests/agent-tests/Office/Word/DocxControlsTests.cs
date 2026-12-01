using DocumentFormat.OpenXml.Packaging;
using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.DocxFixtures;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class DocxControlsTests : TempFolderTestBase
{
    [Fact]
    public void Controls_ReturnsBodyControlsThenHeaderControls()
    {
        var path = DocxFixtures.CreateWithHeader(PathFor("a.docx"),
            header: [Para(InlineControl("head", "H"))],
            body: [Para(InlineControl("first", "1")), BlockControl("second", "2")]);

        using var doc = WordprocessingDocument.Open(path, false);
        var tags = DocxControls.Controls(doc).Select(DocxControls.TagOf).ToList();

        Assert.Equal(new[] { "first", "second", "head" }, tags);
    }

    [Fact]
    public void Controls_IsASnapshotSoCallersCanEditWhileLooping()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("a", "1")), Para(InlineControl("b", "2")));

        using var doc = WordprocessingDocument.Open(path, true);
        var seen = 0;
        foreach (var sdt in DocxControls.Controls(doc))
        {
            sdt.Remove(); // would throw if the sequence were lazy
            seen++;
        }

        Assert.Equal(2, seen);
    }

    [Fact]
    public void Controls_ThrowsWhenDocumentHasNoMainPart()
    {
        using var ms = new MemoryStream();
        using var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        Assert.Throws<InvalidOperationException>(() => DocxControls.Controls(doc).ToList());
    }

    [Fact]
    public void TagOf_ReturnsNullWhenControlHasNoTag()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(InlineControl(null, "x")));

        using var doc = WordprocessingDocument.Open(path, false);
        Assert.Null(DocxControls.TagOf(DocxControls.Controls(doc).Single()));
    }

    [Fact]
    public void TextOf_ReturnsEmptyStringWhenControlHasNoContentElement()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"), Para(new W.SdtRun(Props("broken"))));

        using var doc = WordprocessingDocument.Open(path, false);
        var control = DocxControls.Controls(doc).Single();

        Assert.Null(DocxControls.ContentOf(control));
        Assert.Equal("", DocxControls.TextOf(control));
    }

    [Fact]
    public void ContentOf_ReturnsTheContentElementMatchingTheControlFlavor()
    {
        var path = DocxFixtures.Create(PathFor("a.docx"),
            Para(InlineControl("inline", "x")), BlockControl("block", "y"));

        using var doc = WordprocessingDocument.Open(path, false);
        var controls = DocxControls.Controls(doc).ToList();

        Assert.IsType<W.SdtContentRun>(DocxControls.ContentOf(controls[0]));
        Assert.IsType<W.SdtContentBlock>(DocxControls.ContentOf(controls[1]));
    }
}
