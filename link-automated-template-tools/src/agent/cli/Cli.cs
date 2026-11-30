namespace ProjectLinks.Agent;

/// <summary>
/// Command-line front door. Replaces agent.js (the "serve" command) and the scripts in
/// legacy/ (the "apply" and "register" commands).
///
///   ProjectLinks.Agent.exe                       -> serve
///   ProjectLinks.Agent.exe serve
///   ProjectLinks.Agent.exe apply --folder X [--dry-run]
///   ProjectLinks.Agent.exe apply --once [--registry R]
///   ProjectLinks.Agent.exe register --folder X [--registry R]
///
/// Called from: Program.cs (the only caller).
/// </summary>
public static class Cli
{
    /// <summary>Parsed command-line flags. Only the flags a given command cares about are used.</summary>
    private sealed class Options
    {
        public string? Folder;    // --folder / -f : one project folder
        public string? Registry;  // --registry    : alternate watched.json (tests use a temp file)
        public bool DryRun;       // --dry-run     : report changes without writing
        public bool Once;         // --once        : apply to every folder in the registry
        public bool Help;         // --help / -h
    }

    /// <summary>
    /// Picks the command and runs it. If the first argument doesn't start with "-" it is the
    /// command name; otherwise the command defaults to "serve", so double-clicking the exe
    /// starts the server. Any unexpected exception is printed and becomes exit code 1.
    /// </summary>
    /// <returns>Process exit code: 0 ok, 1 failure or bad usage, 2 sync finished with errors.</returns>
    public static async Task<int> RunAsync(string[] args)
    {
        var hasCommand = args.Length > 0 && !args[0].StartsWith('-');
        var command = hasCommand ? args[0].ToLowerInvariant() : "serve";
        var rest = hasCommand ? args[1..] : args;
        var options = Parse(rest);

        if (options.Help || command == "help") return Usage(0);

        try
        {
            return command switch
            {
                "serve" => await Serve(),
                "apply" => Apply(options),
                "register" => Register(options),
                _ => Usage(1),
            };
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.Message);
            return 1;
        }
    }

    /// <summary>
    /// Hand-rolled flag parser (no library needed for four flags). Unknown arguments are
    /// ignored. Called by RunAsync before dispatching the command.
    /// </summary>
    private static Options Parse(string[] args)
    {
        var o = new Options();
        for (var i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--folder" or "-f": o.Folder = i + 1 < args.Length ? args[++i] : null; break;
                case "--registry": o.Registry = i + 1 < args.Length ? args[++i] : null; break;
                case "--dry-run": o.DryRun = true; break;
                case "--once": o.Once = true; break;
                case "--help" or "-h": o.Help = true; break;
            }
        }
        return o;
    }

    /// <summary>
    /// "apply": sync once and exit. With --folder it syncs that one project; with --once it
    /// syncs every folder listed in watched.json. Port of legacy/index.js and
    /// "legacy/watch.js --once". verify-watch.js calls the --once form.
    /// Unlike the server, this does not retry on locked files.
    /// </summary>
    private static int Apply(Options o)
    {
        IEnumerable<string> folders;
        if (o.Once)
            folders = new WatchRegistry(o.Registry ?? WatchRegistry.DefaultPath()).Load();
        else if (!string.IsNullOrWhiteSpace(o.Folder))
            folders = [Paths.Normalize(o.Folder)];
        else
            return Usage(1);

        var syncer = new FolderSyncer();
        int files = 0, controls = 0, errors = 0;
        foreach (var folder in folders)
        {
            // Console.WriteLine is passed as the logger so each step prints as it happens.
            var r = syncer.Apply(folder, o.DryRun, Console.WriteLine);
            files += r.FilesUpdated;
            controls += r.ControlsUpdated;
            errors += r.Errors.Count;
        }
        Console.WriteLine();
        Console.WriteLine($"Done. Files touched: {files}. Controls updated: {controls}.");
        if (errors > 0) Console.WriteLine($"Warnings/errors: {errors}");
        return errors > 0 ? 2 : 0;
    }

    /// <summary>
    /// "register": add a folder to watched.json without starting anything. Port of
    /// legacy/enable-folder.js. The running agent picks it up on its next start; for a running
    /// agent use the HTTP /watch endpoint instead.
    /// </summary>
    private static int Register(Options o)
    {
        if (string.IsNullOrWhiteSpace(o.Folder)) return Usage(1);
        var folder = Paths.Normalize(o.Folder);
        if (!Directory.Exists(folder))
        {
            Console.Error.WriteLine($"Folder does not exist: {folder}");
            return 1;
        }
        var registry = new WatchRegistry(o.Registry ?? WatchRegistry.DefaultPath());
        registry.Add(folder);
        Console.WriteLine($"Enabled auto-update for: {folder}");
        Console.WriteLine($"Registry: {registry.FilePath}");
        return 0;
    }

    /// <summary>
    /// "serve": run the HTTP server. Exits quietly if another agent is already running for this
    /// user. In the tester build (AGENT_BACKGROUND) there is no console, so output goes to a log file.
    /// </summary>
    private static async Task<int> Serve()
    {
        if (!Background.TryClaimSingleInstance())
        {
            Console.WriteLine("Project Links agent is already running.");
            return 0;
        }
#if AGENT_BACKGROUND
        Background.RedirectConsoleToLogFile();
#endif
        return await AgentServer.RunAsync();
    }

    /// <summary>Prints help text. Returns the exit code it was given so callers can write "return Usage(1)".</summary>
    private static int Usage(int code)
    {
        Console.WriteLine("""
            Project Links agent

            Usage:
              ProjectLinks.Agent serve
              ProjectLinks.Agent apply --folder <dir> [--dry-run]
              ProjectLinks.Agent apply --once [--registry <watched.json>]
              ProjectLinks.Agent register --folder <dir> [--registry <watched.json>]

            Environment:
              OFFICE_LINKS_PORT      HTTP port (default 17834)
              OFFICE_LINKS_WATCHED   path to watched.json
            """);
        return code;
    }
}