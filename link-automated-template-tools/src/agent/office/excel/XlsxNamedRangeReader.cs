using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ProjectLinks.Agent;

/// <summary>
/// Reads the value of an Excel defined name (named range) straight from the .xlsx file, without
/// Excel installed. Registered for sourceKind "xlsx" in FolderSyncer. It reads the value Excel
/// last SAVED, which is why changes only flow after you save.
/// </summary>
public sealed class XlsxNamedRangeReader : IAnchorReader
{
    public string Kind => "xlsx";

    /// <summary>
    /// Looks up the named range, finds the cell it points at, and returns that cell's text.
    /// For a multi-cell range only the top-left cell is read. Returns "" for an empty cell.
    /// Throws with a readable message if the name, sheet, or file is invalid.
    /// </summary>
    public string Read(string absolutePath, string namedRange)
    {
        var fileName = Path.GetFileName(absolutePath);

        // Work on an in-memory copy so we never hold a lock on a workbook Excel has open.
        using var ms = new MemoryStream(FileIo.ReadAllBytesShared(absolutePath));
        using var doc = SpreadsheetDocument.Open(ms, false); // false = read-only

        var wbPart = doc.WorkbookPart ?? throw new InvalidOperationException($"Invalid xlsx: {fileName}");
        var names = wbPart.Workbook?.DefinedNames?.Elements<DefinedName>().ToList()
            ?? throw new InvalidOperationException($"No defined names in {fileName}");

        // The same name can exist at workbook scope and sheet scope; prefer the workbook-scoped one.
        var defined = names
            .Where(d => d.Name?.Value == namedRange)
            .OrderBy(d => d.LocalSheetId?.HasValue == true ? 1 : 0)
            .FirstOrDefault()
            ?? throw new InvalidOperationException($"Named range \"{namedRange}\" not found in {fileName}");

        // The name's text looks like Sheet1!$B$2 -> split into sheet name and cell address.
        var (sheetName, address) = ParseReference(defined.InnerText.Trim());

        // Sheets are found by name; the SDK follows the relationship id to the actual sheet part
        // (the job resolveSheetFile did by hand in the JS version).
        var sheet = wbPart.Workbook!.Sheets?.Elements<Sheet>().FirstOrDefault(s => s.Name?.Value == sheetName)
            ?? throw new InvalidOperationException($"Sheet \"{sheetName}\" not found in workbook");
        var wsPart = (WorksheetPart)wbPart.GetPartById(sheet.Id!.Value!);

        var cell = wsPart.Worksheet?.Descendants<Cell>().FirstOrDefault(c =>
            string.Equals(c.CellReference?.Value, address, StringComparison.OrdinalIgnoreCase));
        return cell is null ? "" : CellText(wbPart, cell);
    }

    /// <summary>
    /// Splits a defined-name reference into sheet and cell. Example:
    /// "'My Sheet'!$B$2:$C$3" becomes ("My Sheet", "B2"). Handles quoted sheet names (including
    /// doubled apostrophes like 'Bob''s Sheet'), strips $ signs, and keeps only the first cell of
    /// a range. Throws if the name points at something that isn't a cell (a formula or constant).
    /// </summary>
    private static (string Sheet, string Address) ParseReference(string reference)
    {
        var bang = reference.LastIndexOf('!');
        if (bang <= 0) throw new InvalidOperationException($"Could not parse named range ref \"{reference}\"");

        var sheet = reference[..bang];
        if (sheet.Length >= 2 && sheet[0] == '\'' && sheet[^1] == '\'')
            sheet = sheet[1..^1].Replace("''", "'");

        var address = reference[(bang + 1)..].Split(':')[0].Replace("$", "");
        if (!System.Text.RegularExpressions.Regex.IsMatch(address, @"^[A-Za-z]+\d+$"))
            throw new InvalidOperationException($"Unsupported cell address \"{address}\"");
        return (sheet, address.ToUpperInvariant());
    }

    /// <summary>
    /// Converts a cell to display text. Excel stores text in several different ways, so this
    /// handles each: inline strings, shared strings (an index into a workbook-wide table),
    /// booleans (1/0 -> TRUE/FALSE), and everything else as the raw stored value. Numbers and
    /// dates therefore come back unformatted (a date is a serial number like 45292).
    /// For formula cells this returns the cached result, not the formula.
    /// </summary>
    private static string CellText(WorkbookPart wbPart, Cell cell)
    {
        var type = cell.DataType;

        if (type is not null && type.Value == CellValues.InlineString)
            return cell.InlineString?.InnerText ?? "";

        var raw = cell.CellValue?.Text;
        if (raw is null) return "";

        if (type is not null && type.Value == CellValues.SharedString)
        {
            // The cell holds an index; the actual text lives in xl/sharedStrings.xml.
            var table = wbPart.SharedStringTablePart?.SharedStringTable;
            var item = table?.Elements<SharedStringItem>().ElementAtOrDefault(int.Parse(raw));
            return item is null ? "" : SharedItemText(item);
        }

        if (type is not null && type.Value == CellValues.Boolean)
            return raw == "1" ? "TRUE" : "FALSE";

        return raw; // numbers (including dates) come back as stored, e.g. "1234.5"
    }

    /// <summary>
    /// Gets the plain text of one shared-string entry. An entry is either a single text node or
    /// several formatted "runs" (e.g. a cell with one bold word); this joins them in order.
    /// </summary>
    private static string SharedItemText(SharedStringItem item) =>
        string.Concat(
            item.Elements<Text>().Select(t => t.Text)
                .Concat(item.Elements<Run>().SelectMany(r => r.Elements<Text>()).Select(t => t.Text)));
}
