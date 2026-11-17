namespace ProjectLinks.Agent;

/// <summary>
/// The "always on" part: keeps a FileSystemWatcher on each registered folder and, when a relevant
/// file changes, runs a sync after a short pause. Port of runtime.js. Created once by AgentServer
/// at startup; the HTTP endpoints call its EnsureWatch / Unwatch / ClearAll / PruneMissing / List.
///
/// Three dictionaries, all keyed by folder path:
///   _watchers - the file-system watcher for each folder
///   _timers   - the debounce timer for each folder
///   _locks    - one semaphore per folder so two syncs of the same folder never overlap
/// All access to them goes through _gate, because watcher events arrive on thread-pool threads.
/// </summary>
public sealed class WatchService : IDisposable
{
    private const int DebounceMs = 600;  // quiet time after the last event before syncing
    private const int RetryMs = 1500;    // wait between retries when a file looks locked
    private const int MaxAttempts = 5;   // total tries per sync before giving up

    private readonly WatchRegistry _registry;
    private readonly FolderSyncer _syncer;
    private readonly object _gate = new();
    private readonly Dictionary<string, FileSystemWatcher> _watchers = new(Paths.Comparer);
    private readonly Dictionary<string, Timer> _timers = new(Paths.Comparer);
    private readonly Dictionary<string, SemaphoreSlim> _locks = new(Paths.Comparer);

    /// <summary>Path of watched.json (shown by /health).</summary>
    public string RegistryPath => _registry.FilePath;

    /// <summary>
    /// Starts the service and immediately re-watches every folder saved in watched.json (each one
    /// gets an initial sync). Folders that no longer exist are dropped from the registry.
    /// </summary>
    public WatchService(WatchRegistry registry, FolderSyncer syncer)
    {
        _registry = registry;
        _syncer = syncer;

        foreach (var folder in _registry.Load())
        {
            if (Directory.Exists(folder))
            {
                try { EnsureWatch(folder, applyNow: true); }
                catch (Exception ex) { Log.Error(ex.Message); }
            }
            else
            {
                _registry.Remove(folder);
                Log.Info($"Skipped missing folder at startup: {folder}");
            }
        }
    }

    /// <summary>
    /// Decides whether a changed file should trigger a sync. Yes for Excel/Word/PowerPoint files and the
    /// catalog; no for Office lock files ("~$..."), ".tmp" and ".bak" files. Note our own
    /// "Report.docx.tmp" is ignored here, which keeps the writer from triggering itself.
    /// Used by the watcher's event handlers.
    /// </summary>
    public static bool IsRelevantChange(string? name)
    {
        if (string.IsNullOrEmpty(name)) return false;
        var file = Path.GetFileName(name);
        if (file.StartsWith("~$")) return false;
        var lower = file.ToLowerInvariant();
        if (lower.EndsWith(".tmp") || lower.EndsWith(".bak")) return false;
        return CatalogStore.FileNames.Any(n => lower == n.ToLowerInvariant())
            || lower.EndsWith(".xlsx") || lower.EndsWith(".xlsm") || lower.EndsWith(".docx")
            || lower.EndsWith(".pptx");
    }

    /// <summary>The folders currently being watched. Shown by /health and returned by /watch.</summary>
    public List<string> List()
    {
        lock (_gate) return _watchers.Keys.ToList();
    }

    /// <summary>
    /// Starts watching a folder (saving it in watched.json) if it isn't watched already, and
    /// optionally schedules a sync right away. Safe to call repeatedly for the same folder.
    /// Called by the HTTP /watch endpoint and by the constructor.
    /// </summary>
    /// <returns>The normalized folder path.</returns>
    public string EnsureWatch(string folder, bool applyNow = true)
    {
        var resolved = Paths.Normalize(folder);
        if (!Directory.Exists(resolved)) throw new InvalidOperationException($"Folder does not exist: {resolved}");

        lock (_gate)
        {
            _registry.Add(resolved);
            if (!_watchers.ContainsKey(resolved))
            {
                try
                {
                    _watchers[resolved] = CreateWatcher(resolved);
                    Log.Info($"Watching {resolved}");
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException($"Could not watch {resolved}: {ex.Message}");
                }
            }
            if (applyNow) Schedule(resolved);
        }
        return resolved;
    }

    /// <summary>
    /// Builds and starts the FileSystemWatcher for one folder. Every create/change/delete/rename
    /// of a relevant file calls <see cref="Schedule"/>. (Excel "saves" by writing a temp file and
    /// renaming it over the original, which is why Renamed matters.) Subfolders aren't watched.
    /// </summary>
    private FileSystemWatcher CreateWatcher(string folder)
    {
        var w = new FileSystemWatcher(folder)
        {
            NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.CreationTime,
            InternalBufferSize = 64 * 1024, // bigger event buffer = fewer dropped events under load
        };
        FileSystemEventHandler onChange = (_, e) => { if (IsRelevantChange(e.Name)) Schedule(folder); };
        w.Changed += onChange;
        w.Created += onChange;
        w.Deleted += onChange;
        w.Renamed += (_, e) => { if (IsRelevantChange(e.Name) || IsRelevantChange(e.OldName)) Schedule(folder); };
        w.Error += (_, e) => Log.Error($"Watch error ({folder}): {e.GetException().Message}");
        w.EnableRaisingEvents = true;
        return w;
    }

    /// <summary>
    /// Debounce: (re)starts a 600 ms countdown for the folder. A single Save fires a burst of
    /// file events; each one restarts the countdown, so only one sync runs after things go quiet.
    /// Called by the watcher event handlers and by EnsureWatch.
    /// </summary>
    private void Schedule(string folder)
    {
        lock (_gate)
        {
            if (!_timers.TryGetValue(folder, out var timer))
            {
                // "_ = ..." starts the async sync without waiting for it to finish.
                timer = new Timer(_ => _ = RunApplyAsync(folder), null, Timeout.Infinite, Timeout.Infinite);
                _timers[folder] = timer;
            }
            timer.Change(DebounceMs, Timeout.Infinite);
        }
    }

    /// <summary>Stops watching a folder and removes it from watched.json. Called by the HTTP /unwatch endpoint.</summary>
    public string Unwatch(string folder)
    {
        var resolved = Paths.Normalize(folder);
        lock (_gate) UnwatchLocked(resolved);
        _registry.Remove(resolved);
        return resolved;
    }

    /// <summary>Disposes and forgets a folder's watcher and timer. Caller must already hold _gate.</summary>
    private void UnwatchLocked(string resolved)
    {
        if (_watchers.Remove(resolved, out var watcher)) watcher.Dispose();
        if (_timers.Remove(resolved, out var timer)) timer.Dispose();
    }

    /// <summary>
    /// Drops folders that no longer exist (deleted or renamed) from both the active watchers and
    /// watched.json. Called every time /health is requested, so the add-in's folder list stays clean.
    /// </summary>
    /// <returns>The folders that were removed.</returns>
    public List<string> PruneMissing()
    {
        var removed = new List<string>();
        lock (_gate)
        {
            foreach (var folder in _watchers.Keys.ToList())
            {
                if (Directory.Exists(folder)) continue;
                UnwatchLocked(folder);
                _registry.Remove(folder);
                removed.Add(folder);
                Log.Info($"Pruned missing folder: {folder}");
            }
            // Also catch registry entries that never had an active watcher.
            foreach (var folder in _registry.Load())
            {
                if (Directory.Exists(folder)) continue;
                _registry.Remove(folder);
                removed.Add(folder);
                Log.Info($"Pruned missing folder from registry: {folder}");
            }
        }
        return removed.Distinct(Paths.Comparer).ToList();
    }

    /// <summary>Stops every watcher and empties watched.json. Called by the HTTP /clear endpoint.</summary>
    public void ClearAll()
    {
        lock (_gate)
        {
            foreach (var folder in _watchers.Keys.ToList()) UnwatchLocked(folder);
        }
        _registry.Clear();
    }

    /// <summary>
    /// Runs a sync for a folder, retrying when a file looks locked (for example the Word document
    /// is open). Fired by the debounce timer. A per-folder semaphore guarantees two syncs of the
    /// same folder never run at once; a second request just waits its turn.
    /// Gives up after MaxAttempts (5) tries, 1.5 s apart, or immediately on a non-temporary error.
    /// </summary>
    public async Task<ApplyResult> RunApplyAsync(string folder)
    {
        SemaphoreSlim gate;
        lock (_gate)
        {
            if (!_locks.TryGetValue(folder, out gate!)) _locks[folder] = gate = new SemaphoreSlim(1, 1);
        }

        await gate.WaitAsync();
        try
        {
            for (var attempt = 1; ; attempt++)
            {
                Log.Info($"Updating {folder}");
                ApplyResult result;
                try
                {
                    result = _syncer.Apply(folder, false, Log.Info);
                }
                catch (Exception ex)
                {
                    // Apply throws only for whole-sync problems (e.g. missing catalog).
                    result = new ApplyResult { Retryable = FolderSyncer.IsTransient(ex) };
                    result.Errors.Add(ex.Message);
                    Log.Error($"Apply failed: {ex.Message}");
                }

                Log.Info($"Done. Files: {result.FilesUpdated}. Controls: {result.ControlsUpdated}. Errors: {result.Errors.Count}.");
                if (result.Retryable && attempt < MaxAttempts)
                {
                    await Task.Delay(RetryMs);
                    continue;
                }
                return result;
            }
        }
        finally
        {
            gate.Release();
        }
    }

    /// <summary>Stops all watchers and timers. Runs when the server shuts down (the "using" in AgentServer).</summary>
    public void Dispose()
    {
        lock (_gate)
        {
            foreach (var w in _watchers.Values) w.Dispose();
            foreach (var t in _timers.Values) t.Dispose();
            _watchers.Clear();
            _timers.Clear();
        }
    }
}
