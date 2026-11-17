namespace ProjectLinks.Agent;

/// <summary>
/// A pointer from an anchor to a content control in a destination .docx.
/// Matches one entry of "links" in .office-links.json.
/// </summary>
public sealed class Link
{
    public string Id { get; set; } = "";
    /// <summary>Which <see cref="Anchor.Id"/> supplies the value.</summary>
    public string AnchorId { get; set; } = "";
    /// <summary>Destination Word file, relative to the project folder.</summary>
    public string TargetRelPath { get; set; } = "";
    /// <summary>Tag (w:tag) of the content control to fill (the add-in generates these with a "dlink_" prefix).</summary>
    public string TargetTag { get; set; } = "";
}