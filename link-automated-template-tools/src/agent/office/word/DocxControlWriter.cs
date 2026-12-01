using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace ProjectLinks.Agent;

/// <summary>
/// Writes values into Word content controls by tag. Compared with the JS writer it:
///  - keeps the formatting of the existing text (bold, color, font),
///  - only rewrites the file when a value actually changed, and
///  - swaps the new file in atomically so a failed write can't corrupt the document.
/// Used by FolderSyncer, once per destination .docx per sync.
/// </summary>
public sealed class DocxControlWriter : ITargetWriter
{
    public string Extension => ".docx";

    /// <summary>
    /// Opens the document, updates every control whose tag appears in <paramref name="tagToValue"/>,
    /// and saves it if anything changed.
    /// </summary>
    /// <param name="path">Full path of the destination .docx.</param>
    /// <param name="tagToValue">Content-control tag -> new text.</param>
    /// <returns>
    /// How many controls actually changed (0 means the file was left untouched).
    /// Throws IOException if Word has the file locked; the watcher catches that and retries.
    /// </returns>
    public int UpdateControls(string path, IReadOnlyDictionary<string, string> tagToValue)
    {
        // Edit an in-memory copy; the real file is only touched at the very end.
        var bytes = FileIo.ReadAllBytesShared(path);
        using var ms = new MemoryStream();
        ms.Write(bytes, 0, bytes.Length);

        var changed = 0;
        using (var doc = WordprocessingDocument.Open(ms, true)) // true = editable
        {
            foreach (var sdt in DocxControls.Controls(doc))
            {
                var tag = DocxControls.TagOf(sdt);
                if (tag is not null && tagToValue.TryGetValue(tag, out var value) && SetText(sdt, value))
                    changed++;
            }
        } // disposing the document flushes the edited package back into ms

        // Important: if nothing changed, don't write. A write fires a file-change event, which
        // triggers another sync; always writing would loop forever.
        if (changed == 0) return 0;

        // Write to a temp file, then swap it in. File.Replace is atomic and fails (IOException)
        // if the destination is locked, leaving the original untouched. The ".tmp" suffix is
        // ignored by the watcher, so our own temp file doesn't trigger a sync.
        var temp = path + ".tmp";
        try
        {
            File.WriteAllBytes(temp, ms.ToArray());
            File.Replace(temp, path, null);
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
        return changed;
    }

    /// <summary>
    /// Puts <paramref name="value"/> into one content control.
    /// If the control already contains text, the new value goes into the FIRST text node so that
    /// run's formatting survives, and any extra text nodes are removed. If the control is empty, a
    /// new run (inside a paragraph for block-level controls) is created. It also clears the
    /// "showing placeholder" flag and grey placeholder style, so the value reads as real content.
    /// </summary>
    /// <returns>True if the control changed; false if it already held this value or can't hold text.</returns>
    private static bool SetText(SdtElement sdt, string value)
    {
        var content = DocxControls.ContentOf(sdt);
        if (content is null) return false;

        var placeholder = sdt.GetFirstChild<SdtProperties>()?.GetFirstChild<ShowingPlaceholder>();
        var texts = content.Descendants<Text>().ToList();
        var current = string.Concat(texts.Select(t => t.Text));

        // Already correct and not showing placeholder prompt text: nothing to do.
        if (current == value && placeholder is null) return false;

        if (texts.Count == 0)
        {
            var run = new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
            if (content is SdtContentRun) content.Append(run);
            else if (content is SdtContentBlock) content.Append(new Paragraph(run));
            else return false; // table cell/row controls with no text: nothing safe to write into
        }
        else
        {
            // Reuse the first text node so its run formatting (bold, color, font) survives.
            texts[0].Text = value;
            texts[0].Space = SpaceProcessingModeValues.Preserve; // keep leading/trailing spaces
            for (var i = 1; i < texts.Count; i++) texts[i].Remove();
        }

        // The control now holds real content, not placeholder prompt text.
        placeholder?.Remove();
        foreach (var run in content.Descendants<Run>())
        {
            var style = run.RunProperties?.RunStyle;
            if (style?.Val?.Value == "PlaceholderText") style.Remove();
        }
        return true;
    }
}
