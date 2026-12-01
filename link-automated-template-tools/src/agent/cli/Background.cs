namespace ProjectLinks.Agent;

/// <summary>
/// Helpers for running the agent unattended (installed, starting at login).
/// Called from: Cli.Serve.
/// </summary>
internal static class Background
{
    // Held for the life of the process. The OS releases it when the process exits or crashes.
    private static Mutex? _instance;

    /// <summary>
    /// Returns true if this is the only agent running for this Windows user. A second copy
    /// (double-click, installer re-run, login + manual start) gets false and should exit,
    /// otherwise it would fail on the already-taken port.
    /// </summary>
    public static bool TryClaimSingleInstance()
    {
        _instance = new Mutex(initiallyOwned: true, @"Local\ProjectLinks.Agent", out var created);
        return created;
    }

    /// <summary>
    /// Sends Console output and errors to %LOCALAPPDATA%\ProjectLinks\agent.log. The tester
    /// build has no console window, so without this every message would vanish.
    /// The log is rolled to agent.log.old at about 1 MB so it can't grow forever.
    /// </summary>
    public static void RedirectConsoleToLogFile()
    {
        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ProjectLinks");
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "agent.log");

        try
        {
            if (File.Exists(path) && new FileInfo(path).Length > 1_000_000)
                File.Move(path, path + ".old", overwrite: true);
        }
        catch (IOException) { /* a viewer has it open; keep appending */ }

        var stream = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
        var writer = TextWriter.Synchronized(new StreamWriter(stream) { AutoFlush = true });
        Console.SetOut(writer);
        Console.SetError(writer);
        Console.WriteLine($"--- agent started {DateTime.Now:yyyy-MM-dd HH:mm:ss} ---");
    }
}