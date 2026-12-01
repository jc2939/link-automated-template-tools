using System.Text;

namespace ProjectLinks.Agent;

/// <summary>
/// File reading that cooperates with Excel and Word, which keep files open while you edit.
/// </summary>
public static class FileIo
{
    /// <summary>
    /// Reads a whole file into memory while allowing other programs to keep it open (and even
    /// rename or delete it). Used by every reader and by the writer, so the agent never holds a
    /// lock on your Office files while parsing them.
    /// </summary>
    public static byte[] ReadAllBytesShared(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Same as <see cref="ReadAllBytesShared"/> but decodes UTF-8 text, detecting and removing a
    /// byte-order mark if present (some editors add one, and JSON parsers reject it).
    /// Used for the catalog and watched.json.
    /// </summary>
    public static string ReadAllTextShared(string path)
    {
        using var reader = new StreamReader(new MemoryStream(ReadAllBytesShared(path)), Encoding.UTF8, true);
        return reader.ReadToEnd();
    }
}