using DocumentFormat.OpenXml.Packaging;

namespace ProjectLinks.Agent;

/// <summary>What happened during one sync of one folder.</summary>
public sealed class ApplyResult
{
    /// <summary>Destination files that actually changed (or would change, in a dry run).</summary>
    public int FilesUpdated;
    /// <summary>Content controls that actually changed (or would change, in a dry run).</summary>
    public int ControlsUpdated;
    /// <summary>Human-readable problems. Errors never stop the sync; they are collected here.</summary>
    public List<string> Errors { get; } = [];
    /// <summary>Anchor id -> value that was read from its source file.</summary>
    public Dictionary<string, string> Values { get; } = [];
    /// <summary>
    /// True when a failure looks temporary (a file is locked or half-saved), so retrying makes
    /// sense. WatchService checks this to decide whether to try again.
    /// </summary>
    public bool Retryable;
}

/// <summary>
/// The core of the agent: one sync of one project folder. Reads every anchor's value from its
/// source file, then writes those values into the linked content controls in the destination
/// Word files. Port of apply.js. Called by WatchService (on file changes) and Cli "apply".
/// </summary>
public sealed class FolderSyncer
{
    private readonly Dictionary<string, IAnchorReader> _readers;
    private readonly Dictionary<string, ITargetWriter> _writers;

    /// <summary>
    /// Registers the available readers (keyed by Kind) and writers (keyed by file extension). To
    /// support a new source type, write an IAnchorReader and add it to the first array; for a new
    /// destination type, write an ITargetWriter and add it to the second.
    /// </summary>
    public FolderSyncer()
    {
        IAnchorReader[] readers = [new XlsxNamedRangeReader(), new DocxControlReader(), new PptxShapeReader()];
        _readers = readers.ToDictionary(r => r.Kind, StringComparer.OrdinalIgnoreCase);

        ITargetWriter[] writers = [new DocxControlWriter(), new PptxShapeWriter()];
        _writers = writers.ToDictionary(w => w.Extension, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Decides whether an exception is worth retrying. Locked files, access-denied, and corrupt
    /// package errors count (Excel mid-save can briefly look like a corrupt zip). A missing file
    /// does not: waiting won't bring it back. Used here to set ApplyResult.Retryable and by
    /// WatchService for exceptions that escape Apply.
    /// </summary>
    public static bool IsTransient(Exception ex) =>
        ex is UnauthorizedAccessException
        || ex is InvalidDataException
        || ex is FileFormatException
        || ex is OpenXmlPackageException
        || (ex is IOException && ex is not FileNotFoundException && ex is not DirectoryNotFoundException);

    /// <summary>
    /// Runs one sync.
    /// Steps: (1) load the catalog, (2) read every anchor's value, (3) group links by destination
    /// file so each .docx is opened once, (4) write the values into each destination.
    /// A failure on one anchor or file is recorded in the result and the sync carries on with the rest.
    /// </summary>
    /// <param name="folderPath">Absolute project folder containing the catalog.</param>
    /// <param name="dryRun">If true, report what would change but write nothing.</param>
    /// <param name="log">Optional progress callback (Console.WriteLine from the CLI, Log.Info from the watcher).</param>
    public ApplyResult Apply(string folderPath, bool dryRun = false, Action<string>? log = null)
    {
        log ??= static _ => { };
        var catalog = CatalogStore.Load(folderPath);
        var result = new ApplyResult();

        // Quick lookup so links can check their anchor exists. TryAdd keeps the first on duplicates.
        var anchorsById = new Dictionary<string, Anchor>();
        foreach (var a in catalog.Anchors) anchorsById.TryAdd(a.Id, a);

        // Step 2: read every anchor value up front.
        ReadAnchors(folderPath, catalog, result, log);

        // Step 3: group links by destination file (slashes normalized so "a\b.docx" == "a/b.docx").
        var byTarget = new Dictionary<string, List<Link>>(Paths.Comparer);
        foreach (var link in catalog.Links)
        {
            var key = link.TargetRelPath.Replace('\\', '/');
            if (!byTarget.TryGetValue(key, out var list)) byTarget[key] = list = [];
            list.Add(link);
        }

        // Step 4: for each destination, build tag -> value and write it.
        foreach (var (target, links) in byTarget)
        {
            var tagToValue = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var link in links)
            {
                if (!anchorsById.ContainsKey(link.AnchorId))
                {
                    result.Errors.Add($"Link {link.Id}: unknown anchor \"{link.AnchorId}\"");
                    continue;
                }
                if (!result.Values.TryGetValue(link.AnchorId, out var value))
                {
                    // The anchor exists but failed to read (error already recorded above).
                    result.Errors.Add($"Link {link.Id}: no value for anchor \"{link.AnchorId}\"");
                    continue;
                }
                tagToValue[link.TargetTag] = value;
            }
            if (tagToValue.Count == 0) continue;

            if (dryRun)
            {
                log($"[dry-run] Would update {tagToValue.Count} control(s) in {target}");
                result.FilesUpdated++;
                result.ControlsUpdated += tagToValue.Count;
                continue;
            }

            // Word and PowerPoint files can be written to; Excel is source-only for now.
            if (!_writers.TryGetValue(Path.GetExtension(target), out var writer))
            {
                result.Errors.Add($"Skipping unsupported target type: {target}");
                continue;
            }

            try
            {
                var count = writer.UpdateControls(Paths.ResolveInside(folderPath, target), tagToValue);
                log(count > 0 ? $"Updated {count} control(s) in {target}" : $"{target} already up to date");
                if (count > 0)
                {
                    result.FilesUpdated++;
                    result.ControlsUpdated += count;
                }
            }
            catch (Exception ex)
            {
                var message = $"{target}: {ex.Message}";
                result.Errors.Add(message);
                result.Retryable |= IsTransient(ex);
                log(message);
            }
        }
        return result;
    }

    /// <summary>
    /// Reads every anchor's current value WITHOUT writing anything. Used by the HTTP GET /values
    /// endpoint so the add-in can show and refresh values in the open Word document. Problems are
    /// collected in the result's Errors, same as Apply.
    /// </summary>
    public ApplyResult ReadValues(string folderPath, Action<string>? log = null)
    {
        var catalog = CatalogStore.Load(folderPath);
        var result = new ApplyResult();
        ReadAnchors(folderPath, catalog, result, log ?? (static _ => { }));
        return result;
    }

    /// <summary>
    /// Reads each anchor in the catalog into result.Values. A failure on one anchor is recorded in
    /// result.Errors (and may mark the result Retryable) and the rest still run. Shared by Apply and ReadValues.
    /// </summary>
    private void ReadAnchors(string folderPath, ProjectCatalog catalog, ApplyResult result, Action<string> log)
    {
        foreach (var anchor in catalog.Anchors)
        {
            try
            {
                var value = ReadAnchor(folderPath, anchor);
                result.Values[anchor.Id] = value;
                log($"Anchor {anchor.Id}: \"{value}\" <- {anchor.SourceRelPath}#{anchor.AnchorId}");
            }
            catch (Exception ex)
            {
                result.Errors.Add(ex.Message);
                result.Retryable |= IsTransient(ex);
                log($"Anchor {anchor.Id}: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Reads one anchor: resolves its source file (safely inside the project folder), checks it
    /// exists, picks the reader for its sourceKind, and returns the value. Throws a readable
    /// message on any problem; Apply catches it and records it as an error.
    /// </summary>
    private string ReadAnchor(string folderPath, Anchor anchor)
    {
        var abs = Paths.ResolveInside(folderPath, anchor.SourceRelPath);
        if (!File.Exists(abs)) throw new FileNotFoundException($"Source file missing: {anchor.SourceRelPath}");
        if (!_readers.TryGetValue(anchor.SourceKind, out var reader))
            throw new InvalidOperationException($"Unsupported source kind \"{anchor.SourceKind}\" for {anchor.Id}");
        return reader.Read(abs, anchor.AnchorId);
    }
}
