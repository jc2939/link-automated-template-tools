namespace ProjectLinks.Agent;

/// <summary>
/// Reads one anchor value out of a source file. There is one implementation per kind of source
/// file. FolderSyncer builds a lookup from <see cref="Kind"/> to reader, so supporting a new
/// source type (say CSV) means writing one class and adding it to the list in FolderSyncer's
/// constructor; nothing else changes.
/// </summary>
public interface IAnchorReader
{
    /// <summary>Matches <see cref="Anchor.SourceKind"/> in the catalog ("xlsx", "docx").</summary>
    string Kind { get; }

    /// <summary>
    /// Returns the current saved value of the anchor.
    /// </summary>
    /// <param name="absolutePath">Full path of the source file (already checked to be inside the project folder).</param>
    /// <param name="anchorId">Named range or content-control tag to look up.</param>
    string Read(string absolutePath, string anchorId);
}
