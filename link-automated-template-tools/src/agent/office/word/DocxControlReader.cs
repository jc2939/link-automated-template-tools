using DocumentFormat.OpenXml.Packaging;

namespace ProjectLinks.Agent;

/// <summary>
/// Reads the text of a Word content control, so a .docx can act as a SOURCE of values (not just
/// a destination). Registered for sourceKind "docx" in FolderSyncer.
/// </summary>
public sealed class DocxControlReader : IAnchorReader
{
    public string Kind => "docx";

    /// <summary>
    /// Returns the text of the first content control whose tag matches. Throws if no control
    /// has that tag. Works on an in-memory copy so a document open in Word isn't locked.
    /// </summary>
    public string Read(string absolutePath, string tag)
    {
        using var ms = new MemoryStream(FileIo.ReadAllBytesShared(absolutePath));
        using var doc = WordprocessingDocument.Open(ms, false); // false = read-only

        foreach (var sdt in DocxControls.Controls(doc))
            if (DocxControls.TagOf(sdt) == tag)
                return DocxControls.TextOf(sdt);

        throw new InvalidOperationException(
            $"Content control tag \"{tag}\" not found in {Path.GetFileName(absolutePath)}");
    }
}
