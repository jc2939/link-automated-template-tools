using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;
using D = ProjectLinks.Agent.Tests.Documents.DocxFixtures;
using X = ProjectLinks.Agent.Tests.Documents.XlsxFixtures;

namespace ProjectLinks.Agent.Tests;

/// <summary>Sets environment variables for the duration of a test and restores them afterwards.</summary>
public sealed class EnvScope : IDisposable
{
    private readonly List<(string Name, string? Original)> _originals = [];

    public EnvScope(params (string Name, string? Value)[] variables)
    {
        foreach (var (name, value) in variables)
        {
            _originals.Add((name, Environment.GetEnvironmentVariable(name)));
            Environment.SetEnvironmentVariable(name, value);
        }
    }

    public void Dispose()
    {
        for (var i = _originals.Count - 1; i >= 0; i--)
            Environment.SetEnvironmentVariable(_originals[i].Name, _originals[i].Original);
    }
}

/// <summary>Redirects Console.Out / Console.Error into strings until disposed.</summary>
public sealed class ConsoleCapture : IDisposable
{
    private readonly TextWriter _oldOut = Console.Out;
    private readonly TextWriter _oldErr = Console.Error;
    private readonly StringWriter _out = new();
    private readonly StringWriter _err = new();

    public ConsoleCapture()
    {
        Console.SetOut(_out);
        Console.SetError(_err);
    }

    public string Out => _out.ToString();
    public string Err => _err.ToString();

    public void Dispose()
    {
        Console.SetOut(_oldOut);
        Console.SetError(_oldErr);
    }
}

/// <summary>Polling helper for tests that wait for the file watcher / debounce timer.</summary>
public static class Wait
{
    public static bool Until(Func<bool> condition, int timeoutMs = 10_000, int pollMs = 50)
    {
        var deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
        while (true)
        {
            try { if (condition()) return true; }
            catch { /* a file may be mid-write; try again */ }
            if (DateTime.UtcNow >= deadline) return false;
            Thread.Sleep(pollMs);
        }
    }
}

/// <summary>A small but complete project: JobInfo.xlsx -> Proposal.docx, plus the catalog.</summary>
public static class ProjectFixtures
{
    public static void CreateStandardProject(string folder, string client = "Acme")
    {
        Directory.CreateDirectory(folder);
        X.Create(
            Path.Combine(folder, "JobInfo.xlsx"),
            sheets: [("Sheet1", new[] { X.Inline("B2", client) })],
            names: [X.Name("ClientName", "Sheet1!$B$2")]);
        D.Create(
            Path.Combine(folder, "Proposal.docx"),
            D.Para(D.InlineControl("dlink_client", "TBD")));
        CatalogStore.Save(folder, """
            {
              "anchors": [
                { "id": "client_name", "sourceRelPath": "JobInfo.xlsx", "sourceKind": "xlsx", "anchorId": "ClientName" }
              ],
              "links": [
                { "id": "l1", "anchorId": "client_name", "targetRelPath": "Proposal.docx", "targetTag": "dlink_client" }
              ]
            }
            """);
    }

    /// <summary>What the "dlink_client" control in Proposal.docx currently says.</summary>
    public static string ProposalClient(string folder) =>
        new DocxControlReader().Read(Path.Combine(folder, "Proposal.docx"), "dlink_client");
}