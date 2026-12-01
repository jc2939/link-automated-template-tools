namespace ProjectLinks.Agent;

/// <summary>
/// A named place in a SOURCE file that holds a value, e.g. the Excel named range "ClientName".
/// Matches one entry of "anchors" in .office-links.json. The add-in writes this file; the
/// agent only reads it.
/// </summary>
public sealed class Anchor
{
    /// <summary>Catalog-internal id that links refer to (e.g. "client_name").</summary>
    public string Id { get; set; } = "";
    /// <summary>Human-friendly name shown in the add-in. The agent never uses it, but keeps it so the schema is complete.</summary>
    public string? Label { get; set; }
    /// <summary>Source file, relative to the project folder (e.g. "JobInfo.xlsx").</summary>
    public string SourceRelPath { get; set; } = "";
    /// <summary>"xlsx" or "docx". Chooses which IAnchorReader reads the value.</summary>
    public string SourceKind { get; set; } = "";
    /// <summary>Name inside the source file: the Excel defined name, or the Word content-control tag.</summary>
    public string AnchorId { get; set; } = "";
}