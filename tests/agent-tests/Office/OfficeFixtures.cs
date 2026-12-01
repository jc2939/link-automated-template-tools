using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace ProjectLinks.Agent.Tests.Documents;

/// <summary>Gives each test class its own temp folder and deletes it afterwards.</summary>
public abstract class TempFolderTestBase : IDisposable
{
    protected string Folder { get; } = Path.Combine(
        Path.GetTempPath(), "ProjectLinks.Agent.Tests", Guid.NewGuid().ToString("N"));

    protected TempFolderTestBase() => Directory.CreateDirectory(Folder);

    protected string PathFor(string fileName) => Path.Combine(Folder, fileName);

    public virtual void Dispose()
    {
        if (Directory.Exists(Folder))
            Directory.Delete(Folder, recursive: true);
    }
}

/// <summary>Builds minimal .docx files containing content controls (w:sdt).</summary>
public static class DocxFixtures
{
    public static string Create(string path, params OpenXmlElement[] body) =>
        CreateWithHeader(path, [], body);

    public static string CreateWithHeader(string path, OpenXmlElement[] header, params OpenXmlElement[] body)
    {
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var main = doc.AddMainDocumentPart();
        main.Document = new W.Document(new W.Body(body));
        if (header.Length > 0)
        {
            var part = main.AddNewPart<HeaderPart>();
            part.Header = new W.Header(header);
        }
        return path; // disposing the document saves it
    }

    public static W.Paragraph Para(params OpenXmlElement[] children) => new(children);

    public static W.SdtProperties Props(string? tag, bool showingPlaceholder = false)
    {
        var props = new W.SdtProperties();
        if (tag is not null) props.Append(new W.Tag { Val = tag });
        if (showingPlaceholder) props.Append(new W.ShowingPlaceholder());
        return props;
    }

    public static W.Run TextRun(string text, bool bold = false, string? style = null)
    {
        var run = new W.Run();
        if (bold || style is not null)
        {
            var props = new W.RunProperties();
            if (style is not null) props.Append(new W.RunStyle { Val = style });
            if (bold) props.Append(new W.Bold());
            run.Append(props);
        }
        run.Append(new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return run;
    }

    /// <summary>Inline (run-level) control holding one run of text.</summary>
    public static W.SdtRun InlineControl(string? tag, string text) =>
        InlineControlRuns(tag, TextRun(text));

    public static W.SdtRun InlineControlRuns(string? tag, params W.Run[] runs)
    {
        var content = new W.SdtContentRun();
        foreach (var r in runs) content.Append(r);
        return new W.SdtRun(Props(tag), content);
    }

    public static W.SdtRun EmptyInlineControl(string? tag) =>
        new(Props(tag), new W.SdtContentRun());

    /// <summary>Inline control that still shows grey placeholder prompt text.</summary>
    public static W.SdtRun PlaceholderControl(string tag, string promptText)
    {
        var content = new W.SdtContentRun();
        content.Append(TextRun(promptText, style: "PlaceholderText"));
        return new W.SdtRun(Props(tag, showingPlaceholder: true), content);
    }

    /// <summary>Block-level control with one paragraph per string.</summary>
    public static W.SdtBlock BlockControl(string? tag, params string[] paragraphs)
    {
        var content = new W.SdtContentBlock();
        foreach (var p in paragraphs) content.Append(new W.Paragraph(TextRun(p)));
        return new W.SdtBlock(Props(tag), content);
    }

    public static W.SdtBlock EmptyBlockControl(string? tag) =>
        new(Props(tag), new W.SdtContentBlock());
}

/// <summary>Builds minimal .pptx files containing named shapes.</summary>
public static class PptxFixtures
{
    /// <summary>One array of shape-tree children per slide.</summary>
    public static string Create(string path, params OpenXmlElement[][] slides)
    {
        using var doc = PresentationDocument.Create(path, PresentationDocumentType.Presentation);
        var presentationPart = doc.AddPresentationPart();
        presentationPart.Presentation = new P.Presentation();

        foreach (var children in slides)
        {
            var tree = new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()));
            tree.Append(children);

            var slidePart = presentationPart.AddNewPart<SlidePart>();
            slidePart.Slide = new P.Slide(new P.CommonSlideData(tree));
        }
        return path;
    }

    private static P.NonVisualShapeProperties NonVisual(string name) =>
        new(new P.NonVisualDrawingProperties { Id = 2U, Name = name },
            new P.NonVisualShapeDrawingProperties(),
            new P.ApplicationNonVisualDrawingProperties());

    /// <summary>A shape with one paragraph per string (plain formatting).</summary>
    public static P.Shape TextShape(string name, params string[] paragraphs)
    {
        var body = new P.TextBody(new A.BodyProperties(), new A.ListStyle());
        foreach (var text in paragraphs)
            body.Append(new A.Paragraph(new A.Run(new A.Text(text))));
        return new P.Shape(NonVisual(name), new P.ShapeProperties(), body);
    }

    /// <summary>A shape with ONE paragraph made of several runs.</summary>
    public static P.Shape RunsShape(string name, params string[] runs)
    {
        var paragraph = new A.Paragraph();
        foreach (var text in runs) paragraph.Append(new A.Run(new A.Text(text)));
        var body = new P.TextBody(new A.BodyProperties(), new A.ListStyle(), paragraph);
        return new P.Shape(NonVisual(name), new P.ShapeProperties(), body);
    }

    /// <summary>A shape whose paragraph is centered and whose run is bold, 24pt.</summary>
    public static P.Shape StyledShape(string name, string text)
    {
        var paragraph = new A.Paragraph(
            new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Center },
            new A.Run(new A.RunProperties { Bold = true, FontSize = 2400 }, new A.Text(text)));
        var body = new P.TextBody(new A.BodyProperties(), new A.ListStyle(), paragraph);
        return new P.Shape(NonVisual(name), new P.ShapeProperties(), body);
    }

    /// <summary>A shape with no text body at all.</summary>
    public static P.Shape NoTextShape(string name) =>
        new(NonVisual(name), new P.ShapeProperties());

    public static P.GroupShape Group(params OpenXmlElement[] children)
    {
        var group = new P.GroupShape(
            new P.NonVisualGroupShapeProperties(
                new P.NonVisualDrawingProperties { Id = 3U, Name = "group" },
                new P.NonVisualGroupShapeDrawingProperties(),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.GroupShapeProperties(new A.TransformGroup()));
        group.Append(children);
        return group;
    }
}

/// <summary>Builds minimal .xlsx files with sheets, cells, defined names and shared strings.</summary>
public static class XlsxFixtures
{
    public static string Create(
        string path,
        IEnumerable<(string Name, S.Cell[] Cells)> sheets,
        IEnumerable<S.DefinedName>? names = null,
        S.SharedStringItem[]? sharedStrings = null)
    {
        using var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var wb = doc.AddWorkbookPart();
        wb.Workbook = new S.Workbook();

        var sheetsElement = new S.Sheets();
        uint sheetId = 1;
        foreach (var (name, cells) in sheets)
        {
            var sheetData = new S.SheetData();
            foreach (var cell in cells)
            {
                var row = new S.Row();
                row.Append(cell);
                sheetData.Append(row);
            }
            var ws = wb.AddNewPart<WorksheetPart>();
            ws.Worksheet = new S.Worksheet(sheetData);
            sheetsElement.Append(new S.Sheet { Id = wb.GetIdOfPart(ws), SheetId = sheetId++, Name = name });
        }
        wb.Workbook.Append(sheetsElement);

        if (names is not null)
        {
            var definedNames = new S.DefinedNames();
            foreach (var n in names) definedNames.Append(n);
            wb.Workbook.Append(definedNames);
        }

        if (sharedStrings is not null)
        {
            var sstPart = wb.AddNewPart<SharedStringTablePart>();
            sstPart.SharedStringTable = new S.SharedStringTable();
            foreach (var item in sharedStrings) sstPart.SharedStringTable.Append(item);
        }
        return path;
    }

    /// <summary>A defined name. Pass localSheetId for a sheet-scoped name.</summary>
    public static S.DefinedName Name(string name, string reference, uint? localSheetId = null)
    {
        var d = new S.DefinedName { Name = name, Text = reference };
        if (localSheetId is { } id) d.LocalSheetId = id;
        return d;
    }

    public static S.Cell Inline(string reference, string text) => new()
    {
        CellReference = reference,
        DataType = S.CellValues.InlineString,
        InlineString = new S.InlineString(new S.Text { Text = text }),
    };

    public static S.Cell Shared(string reference, int index) => new()
    {
        CellReference = reference,
        DataType = S.CellValues.SharedString,
        CellValue = new S.CellValue { Text = index.ToString() },
    };

    /// <summary>A numeric cell holding the raw stored text (e.g. "1234.5" or a date serial).</summary>
    public static S.Cell Number(string reference, string raw) => new()
    {
        CellReference = reference,
        CellValue = new S.CellValue { Text = raw },
    };

    public static S.Cell Bool(string reference, bool value) => new()
    {
        CellReference = reference,
        DataType = S.CellValues.Boolean,
        CellValue = new S.CellValue { Text = value ? "1" : "0" },
    };

    public static S.Cell Formula(string reference, string formula, string cachedResult) => new()
    {
        CellReference = reference,
        CellFormula = new S.CellFormula { Text = formula },
        CellValue = new S.CellValue { Text = cachedResult },
    };

    /// <summary>A cell that exists but has no value.</summary>
    public static S.Cell Blank(string reference) => new() { CellReference = reference };

    public static S.SharedStringItem PlainString(string text) =>
        new(new S.Text { Text = text });

    public static S.SharedStringItem RichString(params string[] runs)
    {
        var item = new S.SharedStringItem();
        foreach (var text in runs)
            item.Append(new S.Run(new S.Text { Text = text, Space = SpaceProcessingModeValues.Preserve }));
        return item;
    }
}
