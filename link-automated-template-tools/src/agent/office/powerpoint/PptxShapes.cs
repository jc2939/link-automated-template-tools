using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace ProjectLinks.Agent;

/// <summary>
/// Shared helpers for finding linked shapes in a PowerPoint presentation. PowerPoint has no
/// content controls, so a shape's NAME (visible in PowerPoint's Selection Pane) plays the role of
/// Word's content-control tag: anchors are named shapes, and links are shapes named "dlink_...".
/// Used by PptxShapeReader and PptxShapeWriter.
/// </summary>
public static class PptxShapes
{
    /// <summary>
    /// Every shape on every slide (including shapes nested in groups). The .ToList() snapshots each
    /// slide so the caller can edit while looping. Slide masters and layouts are not searched.
    /// </summary>
    public static IEnumerable<P.Shape> Shapes(PresentationDocument doc)
    {
        var presentation = doc.PresentationPart
            ?? throw new InvalidOperationException("Invalid pptx (no presentation part)");
        foreach (var slidePart in presentation.SlideParts)
        {
            if (slidePart.Slide is null) continue;
            foreach (var shape in slidePart.Slide.Descendants<P.Shape>().ToList())
                yield return shape;
        }
    }

    /// <summary>The shape's name (what the Selection Pane shows), or null if it has none.</summary>
    public static string? NameOf(P.Shape shape) =>
        shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;

    /// <summary>The shape's text: the text of each paragraph, joined with newlines. "" if it has no text body.</summary>
    public static string TextOf(P.Shape shape) =>
        shape.TextBody is null
            ? ""
            : string.Join("\n", shape.TextBody.Elements<A.Paragraph>()
                .Select(p => string.Concat(p.Descendants<A.Text>().Select(t => t.Text))));
}
