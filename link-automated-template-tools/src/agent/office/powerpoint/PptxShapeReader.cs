using DocumentFormat.OpenXml.Packaging;

namespace ProjectLinks.Agent;

/// <summary>
/// Reads the text of a named PowerPoint shape, so a .pptx can act as a SOURCE of values.
/// Registered for sourceKind "pptx" in FolderSyncer. Like the other readers it works on an
/// in-memory copy, so a presentation open in PowerPoint isn't locked.
/// </summary>
public sealed class PptxShapeReader : IAnchorReader
{
    public string Kind => "pptx";

    /// <summary>
    /// Returns the text of the first shape with this name (on any slide). Throws if there is none.
    /// Multi-paragraph text comes back with newlines between paragraphs.
    /// </summary>
    public string Read(string absolutePath, string shapeName)
    {
        using var ms = new MemoryStream(FileIo.ReadAllBytesShared(absolutePath));
        using var doc = PresentationDocument.Open(ms, false); // false = read-only

        foreach (var shape in PptxShapes.Shapes(doc))
            if (PptxShapes.NameOf(shape) == shapeName)
                return PptxShapes.TextOf(shape);

        throw new InvalidOperationException(
            $"Shape named \"{shapeName}\" not found in {Path.GetFileName(absolutePath)}");
    }
}
