using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace ProjectLinks.Agent;

/// <summary>
/// Writes values into named PowerPoint shapes. Same safety rules as DocxControlWriter: edit an
/// in-memory copy, skip the write entirely when nothing changed, and swap the file in atomically.
/// Text formatting (font, size, color of the first run, paragraph settings) is carried over to the
/// new text. Used by FolderSyncer for ".pptx" destinations.
/// </summary>
public sealed class PptxShapeWriter : ITargetWriter
{
    public string Extension => ".pptx";

    /// <summary>
    /// Updates every shape whose name is a key in <paramref name="tagToValue"/> (the same shape name
    /// on several slides is updated everywhere).
    /// </summary>
    /// <returns>How many shapes changed (0 means the file was left untouched).</returns>
    public int UpdateControls(string path, IReadOnlyDictionary<string, string> tagToValue)
    {
        var bytes = FileIo.ReadAllBytesShared(path);
        using var ms = new MemoryStream();
        ms.Write(bytes, 0, bytes.Length);

        var changed = 0;
        using (var doc = PresentationDocument.Open(ms, true)) // true = editable
        {
            foreach (var shape in PptxShapes.Shapes(doc))
            {
                var name = PptxShapes.NameOf(shape);
                if (name is not null && tagToValue.TryGetValue(name, out var value) && SetText(shape, value))
                    changed++;
            }
        } // disposing flushes the edited slides back into ms

        if (changed == 0) return 0; // no write => no file-change event => no sync loop

        var temp = path + ".tmp"; // ignored by the watcher
        try
        {
            File.WriteAllBytes(temp, ms.ToArray());
            File.Replace(temp, path, null); // throws IOException if PowerPoint has the file locked
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
        return changed;
    }

    /// <summary>
    /// Replaces the shape's text. The first paragraph's settings and the first run's formatting are
    /// reused for every new line, so the text keeps its look. A value with newlines becomes one
    /// paragraph per line. Returns false if the shape has no text body or already holds this value.
    /// </summary>
    private static bool SetText(P.Shape shape, string value)
    {
        var body = shape.TextBody;
        if (body is null) return false;
        if (PptxShapes.TextOf(shape) == value) return false;

        var paragraphs = body.Elements<A.Paragraph>().ToList();
        var template = paragraphs.FirstOrDefault();
        var paragraphProps = template?.GetFirstChild<A.ParagraphProperties>();
        var runProps = template?.Descendants<A.Run>().FirstOrDefault()?.RunProperties;

        foreach (var p in paragraphs) p.Remove();

        var lines = value.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        foreach (var line in lines)
        {
            var paragraph = new A.Paragraph();
            if (paragraphProps is not null) paragraph.Append(paragraphProps.CloneNode(true));
            var run = new A.Run();
            if (runProps is not null) run.Append(runProps.CloneNode(true));
            run.Append(new A.Text(line));
            paragraph.Append(run);
            body.Append(paragraph);
        }
        return true;
    }
}
