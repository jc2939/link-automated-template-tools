using System.Text.Json;

namespace ProjectLinks.Agent;

/// <summary>
/// The localhost HTTP API the Office add-in talks to. Port of agent.js, with the same routes and
/// the same JSON response shapes:
///   GET  /health, /status  -> status + watched folders (also prunes deleted folders)
///   POST /watch    {folder} -> register a folder and sync it now
///   POST /unwatch  {folder} -> stop watching one folder
///   POST /clear             -> stop watching everything
///   POST /catalog  {folder, catalog} -> write .office-links.json into a watched folder
///   GET  /catalog?folder=X  -> read the catalog from a watched folder
///   GET  /values?folder=X   -> current value of every anchor (read from the saved source files)
/// Browser requests are only accepted from the add-in's origin (see OFFICE_LINKS_ORIGINS).
/// Started by Cli for the "serve" command.
/// </summary>
public static class AgentServer
{
    /// <summary>
    /// Builds the web server, wires up the routes, and runs until the process is stopped.
    /// Order matters: the WatchService is created first so folders from watched.json start
    /// syncing immediately, then the HTTP side is built on top of it.
    /// </summary>
    /// <returns>Exit code: 0 on a normal stop, or when another agent already owns the port.</returns>
    public static async Task<int> RunAsync(CancellationToken cancellationToken = default)
    {
        // Port: OFFICE_LINKS_PORT if set (tests use 17835), else 17834, which the add-in expects.
        var port = int.TryParse(Environment.GetEnvironmentVariable("OFFICE_LINKS_PORT"), out var p) ? p : 17834;

        var registry = new WatchRegistry(WatchRegistry.DefaultPath());
        var syncer = new FolderSyncer();
        using var service = new WatchService(registry, syncer);

        var builder = WebApplication.CreateBuilder();
        // 127.0.0.1 only: not reachable from other machines on the network.
        builder.WebHost.UseUrls($"http://127.0.0.1:{port}");
        builder.Logging.SetMinimumLevel(LogLevel.Warning); // keep the console quiet; we log our own messages
        var app = builder.Build();

        // Which web origins may call this server. A browser always sends an Origin header with
        // cross-site requests, so a random web page (origin https://evil.example) is refused here
        // instead of being able to read your document values or write catalogs. Requests with no
        // Origin (PowerShell, the tests, curl) are not browsers and are allowed.
        // Default: the add-in dev server. For a deployed add-in, set OFFICE_LINKS_ORIGINS to a
        // comma-separated list; "*" turns the check off (debugging only).
        var allowedOrigins = (Environment.GetEnvironmentVariable("OFFICE_LINKS_ORIGINS") ?? "https://localhost:3000")
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var anyOrigin = allowedOrigins.Contains("*");

        // Middleware that runs for every request: enforces the origin rule, adds CORS headers for
        // allowed origins, and answers the browser's "preflight" OPTIONS requests directly.
        app.Use(async (ctx, next) =>
        {
            // A same-origin GET carries no Origin header, so a page that tricks the browser into
            // resolving its own hostname to 127.0.0.1 ("DNS rebinding") would skip the check below.
            // Requiring a loopback Host closes that hole.
            var host = ctx.Request.Host.Host;
            if (host != "127.0.0.1" && !host.Equals("localhost", StringComparison.OrdinalIgnoreCase))
            {
                ctx.Response.StatusCode = 403;
                return;
            }

            var origin = ctx.Request.Headers.Origin.ToString();
            if (origin.Length > 0)
            {
                if (!anyOrigin && !allowedOrigins.Contains(origin, StringComparer.OrdinalIgnoreCase))
                {
                    Console.WriteLine($"Rejected request from origin {origin}. Allowed: {string.Join(", ", allowedOrigins)}");
                    ctx.Response.StatusCode = 403;
                    return;
                }
                var h = ctx.Response.Headers;
                h["Access-Control-Allow-Origin"] = origin; // echo back the one allowed origin
                h["Vary"] = "Origin";
                h["Access-Control-Allow-Methods"] = "GET,POST,OPTIONS";
                h["Access-Control-Allow-Headers"] = "Content-Type";
                // Chrome-family browsers require this extra header when a web page calls localhost.
                if (ctx.Request.Headers.ContainsKey("Access-Control-Request-Private-Network"))
                    h["Access-Control-Allow-Private-Network"] = "true";
            }
            if (HttpMethods.IsOptions(ctx.Request.Method))
            {
                ctx.Response.StatusCode = 204;
                return;
            }
            await next();
        });

        // Shared by the GET endpoints: reads ?folder=, normalizes it, and insists it is a folder
        // already registered with /watch (so values and catalogs are only readable for projects the
        // user has opened). Returns the folder, or an error response to send back.
        (string? Folder, IResult? Error) WatchedFolder(HttpRequest req)
        {
            var folder = req.Query["folder"].ToString();
            if (string.IsNullOrWhiteSpace(folder))
                return (null, Results.Json(new { ok = false, error = "Missing folder" }, statusCode: 400));
            var resolved = Paths.Normalize(folder);
            if (!service.List().Contains(resolved, Paths.Comparer))
                return (null, Results.Json(new { ok = false, error = "Folder is not being watched. Call /watch first." }, statusCode: 400));
            return (resolved, null);
        }

        // Handler for both /health and /status. Prunes deleted folders first so the add-in never
        // sees stale entries, then reports the current state.
        IResult Health()
        {
            var pruned = service.PruneMissing();
            return Results.Json(new
            {
                ok = true,
                port,
                registryPath = service.RegistryPath,
                watching = service.List(),
                pruned,
            });
        }
        app.MapGet("/health", Health);
        app.MapGet("/status", Health);

        // Register a folder: start watching it, save it, and sync it now.
        app.MapPost("/watch", (HttpRequest req) => FolderAction(req, folder =>
        {
            var resolved = service.EnsureWatch(folder, applyNow: true);
            return Results.Json(new { ok = true, folder = resolved, watching = service.List() });
        }));

        // Unregister one folder.
        app.MapPost("/unwatch", (HttpRequest req) => FolderAction(req, folder =>
        {
            var resolved = service.Unwatch(folder);
            return Results.Json(new { ok = true, folder = resolved, watching = service.List() });
        }));

        // Unregister everything (no body needed).
        app.MapPost("/clear", () =>
        {
            service.ClearAll();
            return Results.Json(new { ok = true, watching = Array.Empty<string>() });
        });

        // Read the catalog from disk, so the add-in can load a project without a folder picker.
        // exists=false with an empty catalog means the project has no catalog file yet.
        app.MapGet("/catalog", (HttpRequest req) =>
        {
            try
            {
                var (folder, error) = WatchedFolder(req);
                if (error is not null) return error;
                if (CatalogStore.ResolvePath(folder!) is null)
                    return Results.Json(new { ok = true, exists = false, catalog = new ProjectCatalog() });
                return Results.Json(new { ok = true, exists = true, catalog = CatalogStore.Load(folder!) });
            }
            catch (Exception ex)
            {
                return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
            }
        });

        // Current value of every anchor (anchor id -> text), read from the saved source files. The
        // add-in polls this to keep the open Word document up to date, because the agent itself
        // can't write into a document that Word has open.
        app.MapGet("/values", (HttpRequest req) =>
        {
            try
            {
                var (folder, error) = WatchedFolder(req);
                if (error is not null) return error;
                if (CatalogStore.ResolvePath(folder!) is null)
                    return Results.Json(new { ok = true, values = new Dictionary<string, string>(), errors = Array.Empty<string>() });
                var r = syncer.ReadValues(folder!);
                return Results.Json(new { ok = true, values = r.Values, errors = r.Errors });
            }
            catch (Exception ex)
            {
                return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
            }
        });

        // Save the catalog: the add-in runs in a browser sandbox and can't write files, so it sends
        // the catalog here and the agent writes .office-links.json. Only folders that were already
        // registered with /watch are accepted. The write itself triggers a sync (the watcher treats
        // the catalog file as a relevant change).
        app.MapPost("/catalog", async (HttpRequest req) =>
        {
            try
            {
                using var reader = new StreamReader(req.Body);
                var raw = await reader.ReadToEndAsync();
                if (string.IsNullOrWhiteSpace(raw))
                    return Results.Json(new { ok = false, error = "Missing body" }, statusCode: 400);

                using var doc = JsonDocument.Parse(raw);
                var root = doc.RootElement;
                var folder = root.ValueKind == JsonValueKind.Object
                    && root.TryGetProperty("folder", out var f) && f.ValueKind == JsonValueKind.String
                    ? f.GetString() : null;
                if (string.IsNullOrWhiteSpace(folder))
                    return Results.Json(new { ok = false, error = "Missing folder" }, statusCode: 400);
                if (!root.TryGetProperty("catalog", out var catalog) || catalog.ValueKind != JsonValueKind.Object)
                    return Results.Json(new { ok = false, error = "Missing catalog" }, statusCode: 400);

                var resolved = Paths.Normalize(folder);
                if (!service.List().Contains(resolved, Paths.Comparer))
                    return Results.Json(new { ok = false, error = "Folder is not being watched. Call /watch first." }, statusCode: 400);

                var path = CatalogStore.Save(resolved, catalog.GetRawText());
                return Results.Json(new { ok = true, path });
            }
            catch (Exception ex)
            {
                return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
            }
        });

        // Anything else: JSON 404, like the JS agent.
        app.MapFallback(() => Results.Json(new { ok = false, error = "Not found" }, statusCode: 404));

        // Startup banner, printed once Kestrel is actually listening.
        app.Lifetime.ApplicationStarted.Register(() =>
        {
            Console.WriteLine($"Project Links agent on http://127.0.0.1:{port}");
            Console.WriteLine($"Registry: {service.RegistryPath}");
            Console.WriteLine($"Watching {service.List().Count} folder(s). Save Excel to sync linked Word files.");
        });

        try
        {
            await app.RunAsync();
            return 0;
        }
        catch (IOException ex) when (ex.ToString().Contains("address already in use", StringComparison.OrdinalIgnoreCase))
        {
            // Another agent already owns the port. That's fine (start/install races), so exit quietly.
            Console.Error.WriteLine($"Port {port} already in use - agent may already be running.");
            return 0;
        }
    }

    /// <summary>
    /// Shared request handling for /watch and /unwatch: read the "folder" from the JSON body,
    /// answer 400 {"ok":false,"error":"Missing folder"} if it's absent, run the action, and turn
    /// any exception (bad JSON, folder doesn't exist, ...) into a 500 with the message.
    /// </summary>
    /// <param name="action">What to do with the folder; returns the success response.</param>
    private static async Task<IResult> FolderAction(HttpRequest req, Func<string, IResult> action)
    {
        try
        {
            var folder = await ReadFolderAsync(req);
            if (string.IsNullOrWhiteSpace(folder))
                return Results.Json(new { ok = false, error = "Missing folder" }, statusCode: 400);
            return action(folder);
        }
        catch (Exception ex)
        {
            return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
        }
    }

    /// <summary>
    /// Pulls the "folder" string out of a request body like {"folder":"C:\\Jobs\\Acme"}.
    /// Returns null for an empty body or a body without a string "folder" property.
    /// Throws on malformed JSON, which FolderAction reports as a 500.
    /// </summary>
    private static async Task<string?> ReadFolderAsync(HttpRequest req)
    {
        using var reader = new StreamReader(req.Body);
        var raw = await reader.ReadToEndAsync();
        if (string.IsNullOrWhiteSpace(raw)) return null;
        using var doc = JsonDocument.Parse(raw);
        return doc.RootElement.ValueKind == JsonValueKind.Object
            && doc.RootElement.TryGetProperty("folder", out var f)
            && f.ValueKind == JsonValueKind.String
            ? f.GetString()
            : null;
    }
}