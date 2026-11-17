using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace ProjectLinks.Agent;

/// <summary>
/// Shared helpers for finding Word content controls. In the file format a content control is a
/// "w:sdt" element, which the SDK calls an SdtElement (block-level, inline, table-cell, or
/// table-row flavor). Used by both DocxControlReader and DocxControlWriter.
/// </summary>
public static class DocxControls
{
    /// <summary>
    /// The parts of a document that can contain content controls: the body, plus every header and
    /// footer. (The JS version only looked at the body.)
    /// </summary>
    public static IEnumerable<OpenXmlElement> Roots(WordprocessingDocument doc)
    {
        var main = doc.MainDocumentPart ?? throw new InvalidOperationException("Invalid docx (no main document part)");
        if (main.Document is { } body) yield return body;
        foreach (var h in main.HeaderParts) if (h.Header is { } header) yield return header;
        foreach (var f in main.FooterParts) if (f.Footer is { } footer) yield return footer;
    }

    /// <summary>
    /// Every content control in the document. The .ToList() takes a snapshot so the caller can
    /// edit the document while looping without the collection changing underneath it.
    /// </summary>
    public static IEnumerable<SdtElement> Controls(WordprocessingDocument doc) =>
        Roots(doc).SelectMany(r => r.Descendants<SdtElement>().ToList());

    /// <summary>
    /// The control's tag (the w:tag value the add-in assigns, e.g. "dlink_lnk_report_client"),
    /// or null if the control has no tag. This is what links in the catalog match against.
    /// </summary>
    public static string? TagOf(SdtElement sdt) =>
        sdt.GetFirstChild<SdtProperties>()?.GetFirstChild<Tag>()?.Val?.Value;

    /// <summary>
    /// The element holding what the user sees inside the control (w:sdtContent). Its concrete type
    /// depends on the control flavor, hence the four-way check. Null if the control is malformed.
    /// </summary>
    public static OpenXmlElement? ContentOf(SdtElement sdt) =>
        sdt.ChildElements.FirstOrDefault(c =>
            c is SdtContentBlock or SdtContentRun or SdtContentCell or SdtContentRow);

    /// <summary>Concatenated text of everything inside the control ("" if empty).</summary>
    public static string TextOf(SdtElement sdt) =>
        ContentOf(sdt) is { } content ? string.Concat(content.Descendants<Text>().Select(t => t.Text)) : "";
}
