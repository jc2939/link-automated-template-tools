using ProjectLinks.Agent;
using static ProjectLinks.Agent.Tests.Documents.XlsxFixtures;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace ProjectLinks.Agent.Tests.Documents;

public sealed class XlsxNamedRangeReaderTests : TempFolderTestBase
{
    private readonly XlsxNamedRangeReader _reader = new();

    /// <summary>One sheet called "Sheet1" with the given cells and one defined name pointing at it.</summary>
    private string Book(string name, string reference, params S.Cell[] cells) =>
        XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", cells)],
            names: [Name(name, reference)]);

    [Fact]
    public void Kind_IsXlsx() => Assert.Equal("xlsx", _reader.Kind);

    // ----- cell types -----

    [Fact]
    public void Read_ReturnsInlineString()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Inline("B2", "Acme Corp"));

        Assert.Equal("Acme Corp", _reader.Read(path, "ClientName"));
    }

    [Fact]
    public void Read_ReturnsSharedString()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", new[] { Shared("B2", 1) })],
            names: [Name("ClientName", "Sheet1!$B$2")],
            sharedStrings: [PlainString("ignored"), PlainString("Acme Corp")]);

        Assert.Equal("Acme Corp", _reader.Read(path, "ClientName"));
    }

    [Fact]
    public void Read_JoinsRichTextRunsOfASharedString()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", new[] { Shared("B2", 0) })],
            names: [Name("ClientName", "Sheet1!$B$2")],
            sharedStrings: [RichString("Hello, ", "world")]);

        Assert.Equal("Hello, world", _reader.Read(path, "ClientName"));
    }

    [Fact]
    public void Read_ReturnsEmptyStringWhenSharedStringIndexIsOutOfRange()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", new[] { Shared("B2", 5) })],
            names: [Name("ClientName", "Sheet1!$B$2")],
            sharedStrings: [PlainString("only one")]);

        Assert.Equal("", _reader.Read(path, "ClientName"));
    }

    [Theory]
    [InlineData("1234.5")]
    [InlineData("45292")] // a date: comes back as the unformatted serial number
    [InlineData("-0.25")]
    public void Read_ReturnsNumbersExactlyAsStored(string raw)
    {
        var path = Book("Amount", "Sheet1!$B$2", Number("B2", raw));

        Assert.Equal(raw, _reader.Read(path, "Amount"));
    }

    [Theory]
    [InlineData(true, "TRUE")]
    [InlineData(false, "FALSE")]
    public void Read_ConvertsBooleans(bool stored, string expected)
    {
        var path = Book("Flag", "Sheet1!$B$2", Bool("B2", stored));

        Assert.Equal(expected, _reader.Read(path, "Flag"));
    }

    [Fact]
    public void Read_ReturnsCachedResultOfAFormulaCell()
    {
        var path = Book("Total", "Sheet1!$B$2", Formula("B2", "SUM(A1:A3)", "60"));

        Assert.Equal("60", _reader.Read(path, "Total"));
    }

    [Fact]
    public void Read_ReturnsEmptyStringForACellWithNoValue()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Blank("B2"));

        Assert.Equal("", _reader.Read(path, "ClientName"));
    }

    [Fact]
    public void Read_ReturnsEmptyStringWhenTheCellDoesNotExistInTheSheet()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Inline("A1", "elsewhere"));

        Assert.Equal("", _reader.Read(path, "ClientName"));
    }

    // ----- reference parsing -----

    [Fact]
    public void Read_UsesTheTopLeftCellOfAMultiCellRange()
    {
        var path = Book("Block", "Sheet1!$B$2:$C$3",
            Inline("B2", "top-left"), Inline("C3", "bottom-right"));

        Assert.Equal("top-left", _reader.Read(path, "Block"));
    }

    [Fact]
    public void Read_AcceptsLowercaseAndAbsoluteReferences()
    {
        var path = Book("ClientName", "Sheet1!$b$2", Inline("B2", "Acme"));

        Assert.Equal("Acme", _reader.Read(path, "ClientName"));
    }

    [Theory]
    [InlineData("My Sheet", "'My Sheet'!$A$1")]
    [InlineData("Bob's Sheet", "'Bob''s Sheet'!$A$1")]
    public void Read_HandlesQuotedSheetNames(string sheetName, string reference)
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [(sheetName, new[] { Inline("A1", "found it") })],
            names: [Name("Target", reference)]);

        Assert.Equal("found it", _reader.Read(path, "Target"));
    }

    [Theory]
    [InlineData("42", "Could not parse")]              // constant, no sheet reference
    [InlineData("!A1", "Could not parse")]             // empty sheet name
    [InlineData("Sheet1!$A:$A", "Unsupported cell address")]   // whole column
    [InlineData("Sheet1!$A$1+1", "Unsupported cell address")]  // formula
    public void Read_ThrowsForNamesThatDoNotPointAtACell(string reference, string expectedMessage)
    {
        var path = Book("Bad", reference, Inline("A1", "x"));

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "Bad"));

        Assert.Contains(expectedMessage, ex.Message);
    }

    // ----- name lookup -----

    [Fact]
    public void Read_PrefersTheWorkbookScopedNameOverASheetScopedOne()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets:
            [
                ("Sheet1", new[] { Inline("B2", "workbook scope") }),
                ("Sheet2", new[] { Inline("B2", "sheet scope") }),
            ],
            names:
            [
                Name("Pick", "Sheet2!$B$2", localSheetId: 0), // listed first on purpose
                Name("Pick", "Sheet1!$B$2"),
            ]);

        Assert.Equal("workbook scope", _reader.Read(path, "Pick"));
    }

    [Fact]
    public void Read_FallsBackToASheetScopedNameWhenNoWorkbookScopedOneExists()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", new[] { Inline("B2", "local only") })],
            names: [Name("Pick", "Sheet1!$B$2", localSheetId: 0)]);

        Assert.Equal("local only", _reader.Read(path, "Pick"));
    }

    [Fact]
    public void Read_NameMatchingIsCaseSensitive()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Inline("B2", "Acme"));

        Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "clientname"));
    }

    // ----- errors -----

    [Fact]
    public void Read_ThrowsHelpfulErrorWhenNameIsNotFound()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Inline("B2", "Acme"));

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "Missing"));

        Assert.Contains("Missing", ex.Message);
        Assert.Contains("book.xlsx", ex.Message);
    }

    [Fact]
    public void Read_ThrowsWhenWorkbookHasNoDefinedNamesAtAll()
    {
        var path = XlsxFixtures.Create(
            PathFor("book.xlsx"),
            sheets: [("Sheet1", new[] { Inline("A1", "x") })]);

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "Anything"));

        Assert.Contains("No defined names", ex.Message);
        Assert.Contains("book.xlsx", ex.Message);
    }

    [Fact]
    public void Read_ThrowsWhenTheReferencedSheetDoesNotExist()
    {
        var path = Book("Ghost", "Gone!$A$1", Inline("A1", "x"));

        var ex = Assert.Throws<InvalidOperationException>(() => _reader.Read(path, "Ghost"));

        Assert.Contains("Gone", ex.Message);
    }

    [Fact]
    public void Read_ThrowsIOExceptionWhenFileDoesNotExist()
    {
        Assert.ThrowsAny<IOException>(() => _reader.Read(PathFor("nope.xlsx"), "ClientName"));
    }

    [Fact]
    public void Read_WorksWhileAnotherProcessHasTheFileOpen()
    {
        var path = Book("ClientName", "Sheet1!$B$2", Inline("B2", "Acme"));

        // Simulates Excel holding the workbook open.
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);

        Assert.Equal("Acme", _reader.Read(path, "ClientName"));
    }
}
