namespace ProjectLinks.Agent;

/// <summary>
/// Writes linked values into one kind of DESTINATION file (the counterpart of IAnchorReader, which
/// reads SOURCE files). FolderSyncer picks the writer by file extension, so supporting a new
/// destination type means writing one class and adding it to the list in FolderSyncer's constructor.
/// </summary>
public interface ITargetWriter
{
    /// <summary>File extension this writer handles, including the dot (".docx", ".pptx").</summary>
    string Extension { get; }

    /// <summary>
    /// Sets the text of every linked element whose identifier appears in <paramref name="tagToValue"/>
    /// (a content-control tag in Word, a shape name in PowerPoint) and saves the file if anything
    /// changed. Must not touch the file when nothing changed, or the watcher would re-trigger itself.
    /// </summary>
    /// <returns>How many elements actually changed.</returns>
    int UpdateControls(string path, IReadOnlyDictionary<string, string> tagToValue);
}
