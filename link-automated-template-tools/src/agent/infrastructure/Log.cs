namespace ProjectLinks.Agent;

/// <summary>Minimal console logger with timestamps. The agent's only output channel.</summary>
public static class Log
{
    /// <summary>Normal progress message (stdout). Also passed as the log callback to FolderSyncer.Apply.</summary>
    public static void Info(string message) =>
        Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}");

    /// <summary>Problem message (stderr).</summary>
    public static void Error(string message) =>
        Console.Error.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}");
}