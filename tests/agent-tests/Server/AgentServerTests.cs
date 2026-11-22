using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;

namespace ProjectLinks.Agent.Tests.Server;

/// <summary>
/// Starts the real agent in-process on a free port. REQUIRES one small change in AgentServer.cs:
///   public static async Task<int> RunAsync(CancellationToken cancellationToken = default)
///   ...
///   await app.RunAsync(cancellationToken);
/// (Cli keeps calling RunAsync() with no arguments.)
/// </summary>
public sealed class AgentServerFixture : IDisposable
{
    public const string AllowedOrigin = "https://addin.test";

    public string BaseDir { get; }
    public int Port { get; }
    public string RegistryFile { get; }
    public HttpClient Http { get; }

    private readonly EnvScope _env;
    private readonly CancellationTokenSource _cts = new();
    private readonly Task<int> _server;

    public AgentServerFixture()
    {
        BaseDir = Path.Combine(Path.GetTempPath(), "ProjectLinks.Agent.Tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(BaseDir);
        RegistryFile = Path.GetFullPath(Path.Combine(BaseDir, "watched.json"));
        Port = FreePort();

        _env = new EnvScope(
            ("OFFICE_LINKS_PORT", Port.ToString()),
            ("OFFICE_LINKS_WATCHED", RegistryFile),
            ("OFFICE_LINKS_ORIGINS", AllowedOrigin));

        Http = new HttpClient { BaseAddress = new Uri($"http://127.0.0.1:{Port}") };
        _server = Task.Run(() => AgentServer.RunAsync(_cts.Token));
        WaitUntilReady();
    }

    private static int FreePort()
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        var port = ((IPEndPoint)listener.LocalEndpoint).Port;
        listener.Stop();
        return port;
    }

    private void WaitUntilReady()
    {
        var deadline = DateTime.UtcNow.AddSeconds(15);
        while (DateTime.UtcNow < deadline)
        {
            if (_server.IsCompleted)
                throw new InvalidOperationException("The agent stopped during startup (port already in use?).");
            try
            {
                using var response = Http.GetAsync("/health").GetAwaiter().GetResult();
                if (response.IsSuccessStatusCode) return;
            }
            catch (HttpRequestException) { /* not listening yet */ }
            Thread.Sleep(50);
        }
        throw new TimeoutException("The agent did not start listening within 15 seconds.");
    }

    public void Dispose()
    {
        _cts.Cancel();
        try { _server.Wait(TimeSpan.FromSeconds(10)); } catch { /* shutting down */ }
        Http.Dispose();
        _cts.Dispose();
        _env.Dispose();
        try { Directory.Delete(BaseDir, recursive: true); } catch { /* best effort */ }
    }
}

public sealed class AgentServerTests : TempFolderTestBase, IClassFixture<AgentServerFixture>
{
    private readonly AgentServerFixture _server;

    public AgentServerTests(AgentServerFixture server) => _server = server;

    private string Project => Path.Combine(Folder, "project");

    /// <summary>Stop the server watching this test's folders before the folder is deleted.</summary>
    public override void Dispose()
    {
        try { _server.Http.PostAsync("/clear", null).GetAwaiter().GetResult().Dispose(); } catch { }
        base.Dispose();
    }

    // ----- request helpers -----

    private sealed record Reply(HttpStatusCode Status, JsonElement Json, HttpResponseHeaders Headers);

    private async Task<Reply> Send(
        HttpMethod method, string url, object? body = null, string? rawBody = null,
        string? origin = null, bool privateNetwork = false)
    {
        using var request = new HttpRequestMessage(method, url);
        if (rawBody is not null) request.Content = new StringContent(rawBody, Encoding.UTF8, "application/json");
        else if (body is not null) request.Content = JsonContent.Create(body);
        if (origin is not null) request.Headers.TryAddWithoutValidation("Origin", origin);
        if (privateNetwork) request.Headers.TryAddWithoutValidation("Access-Control-Request-Private-Network", "true");

        using var response = await _server.Http.SendAsync(request);
        var text = await response.Content.ReadAsStringAsync();
        var json = default(JsonElement);
        if (text.Length > 0)
        {
            using var doc = JsonDocument.Parse(text);
            json = doc.RootElement.Clone();
        }
        return new Reply(response.StatusCode, json, response.Headers);
    }

    private static List<string?> Strings(JsonElement array) =>
        array.EnumerateArray().Select(e => e.GetString()).ToList();

    private static string Query(string folder) => "?folder=" + Uri.EscapeDataString(folder);

    private async Task WatchProject()
    {
        var reply = await Send(HttpMethod.Post, "/watch", new { folder = Project });
        Assert.Equal(HttpStatusCode.OK, reply.Status);
    }

    // ----- /health and /status -----

    [Fact]
    public async Task Health_ReportsPortRegistryPathAndWatchedFolders()
    {
        var reply = await Send(HttpMethod.Get, "/health");

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.True(reply.Json.GetProperty("ok").GetBoolean());
        Assert.Equal(_server.Port, reply.Json.GetProperty("port").GetInt32());
        Assert.Equal(_server.RegistryFile, reply.Json.GetProperty("registryPath").GetString());
        Assert.Equal(JsonValueKind.Array, reply.Json.GetProperty("watching").ValueKind);
        Assert.Equal(JsonValueKind.Array, reply.Json.GetProperty("pruned").ValueKind);
    }

    [Fact]
    public async Task Status_BehavesLikeHealth()
    {
        var reply = await Send(HttpMethod.Get, "/status");

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.True(reply.Json.GetProperty("ok").GetBoolean());
    }

    [Fact]
    public async Task Health_PrunesRegistryEntriesForFoldersThatNoLongerExist()
    {
        var gone = Path.Combine(Folder, "gone");
        new WatchRegistry(_server.RegistryFile).Save([gone]);

        var reply = await Send(HttpMethod.Get, "/health");

        Assert.Contains(Paths.Normalize(gone), Strings(reply.Json.GetProperty("pruned")));
        Assert.DoesNotContain(Paths.Normalize(gone), new WatchRegistry(_server.RegistryFile).Load());
    }

    // ----- /watch -----

    [Fact]
    public async Task Watch_RegistersTheFolder_AndSyncsItRightAway()
    {
        ProjectFixtures.CreateStandardProject(Project);

        var reply = await Send(HttpMethod.Post, "/watch", new { folder = Project });

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Equal(Paths.Normalize(Project), reply.Json.GetProperty("folder").GetString());
        Assert.Contains(Paths.Normalize(Project), Strings(reply.Json.GetProperty("watching")));
        Assert.True(Wait.Until(() => ProjectFixtures.ProposalClient(Project) == "Acme"));
    }

    [Theory]
    [InlineData("")]                     // empty body
    [InlineData("{}")]                   // no folder
    [InlineData("""{ "folder": 5 }""")]  // folder is not a string
    [InlineData("""{ "folder": "  " }""")]
    [InlineData("[]")]                   // not an object
    public async Task Watch_RejectsBodiesWithoutAFolder(string raw)
    {
        var reply = await Send(HttpMethod.Post, "/watch", rawBody: raw);

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
        Assert.False(reply.Json.GetProperty("ok").GetBoolean());
        Assert.Equal("Missing folder", reply.Json.GetProperty("error").GetString());
    }

    [Fact]
    public async Task Watch_ReturnsServerErrorForMalformedJson()
    {
        var reply = await Send(HttpMethod.Post, "/watch", rawBody: "{ nope");

        Assert.Equal(HttpStatusCode.InternalServerError, reply.Status);
        Assert.False(reply.Json.GetProperty("ok").GetBoolean());
    }

    [Fact]
    public async Task Watch_ReturnsServerErrorWhenTheFolderDoesNotExist()
    {
        var reply = await Send(HttpMethod.Post, "/watch", new { folder = Path.Combine(Folder, "missing") });

        Assert.Equal(HttpStatusCode.InternalServerError, reply.Status);
        Assert.Contains("Folder does not exist", reply.Json.GetProperty("error").GetString());
    }

    // ----- /unwatch and /clear -----

    [Fact]
    public async Task Unwatch_StopsWatchingTheFolder()
    {
        Directory.CreateDirectory(Project);
        await WatchProject();

        var reply = await Send(HttpMethod.Post, "/unwatch", new { folder = Project });

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.DoesNotContain(Paths.Normalize(Project), Strings(reply.Json.GetProperty("watching")));
    }

    [Fact]
    public async Task Unwatch_RejectsABodyWithoutAFolder()
    {
        var reply = await Send(HttpMethod.Post, "/unwatch", rawBody: "{}");

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
    }

    [Fact]
    public async Task Clear_StopsWatchingEverything()
    {
        Directory.CreateDirectory(Project);
        await WatchProject();

        var reply = await Send(HttpMethod.Post, "/clear");

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Empty(Strings(reply.Json.GetProperty("watching")));
        Assert.Empty(new WatchRegistry(_server.RegistryFile).Load());
    }

    // ----- GET /catalog -----

    [Fact]
    public async Task GetCatalog_RequiresAFolderParameter()
    {
        var reply = await Send(HttpMethod.Get, "/catalog");

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
        Assert.Equal("Missing folder", reply.Json.GetProperty("error").GetString());
    }

    [Fact]
    public async Task GetCatalog_RefusesFoldersThatAreNotWatched()
    {
        Directory.CreateDirectory(Project);

        var reply = await Send(HttpMethod.Get, "/catalog" + Query(Project));

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
        Assert.Contains("not being watched", reply.Json.GetProperty("error").GetString());
    }

    [Fact]
    public async Task GetCatalog_ReportsExistsFalseWhenTheProjectHasNoCatalogYet()
    {
        Directory.CreateDirectory(Project);
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/catalog" + Query(Project));

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.False(reply.Json.GetProperty("exists").GetBoolean());
        Assert.Equal(0, reply.Json.GetProperty("catalog").GetProperty("anchors").GetArrayLength());
    }

    [Fact]
    public async Task GetCatalog_ReturnsTheCatalogFromDisk()
    {
        ProjectFixtures.CreateStandardProject(Project);
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/catalog" + Query(Project));

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.True(reply.Json.GetProperty("exists").GetBoolean());
        var anchors = reply.Json.GetProperty("catalog").GetProperty("anchors");
        Assert.Equal("client_name", anchors[0].GetProperty("id").GetString());
    }

    [Fact]
    public async Task GetCatalog_ReturnsServerErrorWhenTheCatalogIsMalformed()
    {
        Directory.CreateDirectory(Project);
        File.WriteAllText(Path.Combine(Project, CatalogStore.FileName), "{ not json");
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/catalog" + Query(Project));

        Assert.Equal(HttpStatusCode.InternalServerError, reply.Status);
        Assert.False(reply.Json.GetProperty("ok").GetBoolean());
    }

    // ----- GET /values -----

    [Fact]
    public async Task Values_RefusesFoldersThatAreNotWatched()
    {
        Directory.CreateDirectory(Project);

        var reply = await Send(HttpMethod.Get, "/values" + Query(Project));

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
    }

    [Fact]
    public async Task Values_ReturnsEmptyValuesWhenThereIsNoCatalog()
    {
        Directory.CreateDirectory(Project);
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/values" + Query(Project));

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Empty(reply.Json.GetProperty("values").EnumerateObject());
        Assert.Equal(0, reply.Json.GetProperty("errors").GetArrayLength());
    }

    [Fact]
    public async Task Values_ReturnsEachAnchorsCurrentValue()
    {
        ProjectFixtures.CreateStandardProject(Project, "Acme");
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/values" + Query(Project));

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Equal("Acme", reply.Json.GetProperty("values").GetProperty("client_name").GetString());
    }

    [Fact]
    public async Task Values_ReportsProblemsReadingSources()
    {
        ProjectFixtures.CreateStandardProject(Project);
        File.Delete(Path.Combine(Project, "JobInfo.xlsx"));
        await WatchProject();

        var reply = await Send(HttpMethod.Get, "/values" + Query(Project));

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Equal(1, reply.Json.GetProperty("errors").GetArrayLength());
        Assert.Empty(reply.Json.GetProperty("values").EnumerateObject());
    }

    // ----- POST /catalog -----

    [Fact]
    public async Task PostCatalog_WritesTheCatalogFileForAWatchedFolder()
    {
        Directory.CreateDirectory(Project);
        await WatchProject();
        var catalog = new
        {
            version = 99,
            anchors = new[] { new { id = "a1", sourceRelPath = "JobInfo.xlsx", sourceKind = "xlsx", anchorId = "ClientName" } },
            links = Array.Empty<object>(),
        };

        var reply = await Send(HttpMethod.Post, "/catalog", new { folder = Project, catalog });

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        var expectedPath = Path.Combine(Paths.Normalize(Project), CatalogStore.FileName);
        Assert.Equal(expectedPath, reply.Json.GetProperty("path").GetString());
        var saved = CatalogStore.Load(Project);
        Assert.Equal(1, saved.Version);
        Assert.Equal("a1", Assert.Single(saved.Anchors).Id);
    }

    [Theory]
    [InlineData("", "Missing body")]
    [InlineData("""{ "catalog": {} }""", "Missing folder")]
    [InlineData("""{ "folder": "x" }""", "Missing catalog")]
    [InlineData("""{ "folder": "x", "catalog": [] }""", "Missing catalog")]
    public async Task PostCatalog_ValidatesTheBody(string raw, string expectedError)
    {
        var reply = await Send(HttpMethod.Post, "/catalog", rawBody: raw);

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
        Assert.Equal(expectedError, reply.Json.GetProperty("error").GetString());
    }

    [Fact]
    public async Task PostCatalog_RefusesFoldersThatAreNotWatched()
    {
        Directory.CreateDirectory(Project);

        var reply = await Send(HttpMethod.Post, "/catalog", new { folder = Project, catalog = new { anchors = Array.Empty<object>() } });

        Assert.Equal(HttpStatusCode.BadRequest, reply.Status);
        Assert.Contains("not being watched", reply.Json.GetProperty("error").GetString());
        Assert.False(File.Exists(Path.Combine(Project, CatalogStore.FileName)));
    }

    [Fact]
    public async Task PostCatalog_ReturnsServerErrorForMalformedJson()
    {
        var reply = await Send(HttpMethod.Post, "/catalog", rawBody: "{ nope");

        Assert.Equal(HttpStatusCode.InternalServerError, reply.Status);
    }

    // ----- fallback route -----

    [Theory]
    [InlineData("GET")]
    [InlineData("POST")]
    public async Task UnknownRoutes_ReturnAJson404(string method)
    {
        var reply = await Send(new HttpMethod(method), "/nope");

        Assert.Equal(HttpStatusCode.NotFound, reply.Status);
        Assert.Equal("Not found", reply.Json.GetProperty("error").GetString());
    }

    // ----- origin / CORS rules -----

    [Fact]
    public async Task RequestsWithoutAnOriginAreAllowed_AndGetNoCorsHeaders()
    {
        var reply = await Send(HttpMethod.Get, "/health");

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.False(reply.Headers.Contains("Access-Control-Allow-Origin"));
    }

    [Fact]
    public async Task RequestsFromAnUnlistedOriginAreRefusedWith403()
    {
        var reply = await Send(HttpMethod.Get, "/health", origin: "https://evil.example");

        Assert.Equal(HttpStatusCode.Forbidden, reply.Status);
    }

    [Fact]
    public async Task RequestsFromTheAllowedOriginGetCorsHeaders()
    {
        var reply = await Send(HttpMethod.Get, "/health", origin: AgentServerFixture.AllowedOrigin);

        Assert.Equal(HttpStatusCode.OK, reply.Status);
        Assert.Equal(AgentServerFixture.AllowedOrigin, reply.Headers.GetValues("Access-Control-Allow-Origin").Single());
        Assert.Contains("Origin", reply.Headers.GetValues("Vary").SelectMany(v => v.Split(',', StringSplitOptions.TrimEntries)));
    }

    [Fact]
    public async Task OriginMatchingIgnoresCase()
    {
        var reply = await Send(HttpMethod.Get, "/health", origin: AgentServerFixture.AllowedOrigin.ToUpperInvariant());

        Assert.Equal(HttpStatusCode.OK, reply.Status);
    }

    [Fact]
    public async Task PreflightRequestsAreAnsweredDirectlyWith204()
    {
        var reply = await Send(HttpMethod.Options, "/watch",
            origin: AgentServerFixture.AllowedOrigin, privateNetwork: true);

        Assert.Equal(HttpStatusCode.NoContent, reply.Status);
        Assert.Equal("GET,POST,OPTIONS", reply.Headers.GetValues("Access-Control-Allow-Methods").Single());
        Assert.Equal("Content-Type", reply.Headers.GetValues("Access-Control-Allow-Headers").Single());
        Assert.Equal("true", reply.Headers.GetValues("Access-Control-Allow-Private-Network").Single());
    }

    [Fact]
    public async Task PreflightFromAnUnlistedOriginIsRefused()
    {
        var reply = await Send(HttpMethod.Options, "/watch", origin: "https://evil.example");

        Assert.Equal(HttpStatusCode.Forbidden, reply.Status);
    }

    [Fact]
    public async Task OptionsWithoutAnOriginIsAlsoAnswerdWith204()
    {
        var reply = await Send(HttpMethod.Options, "/watch");

        Assert.Equal(HttpStatusCode.NoContent, reply.Status);
    }
}