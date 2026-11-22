using System.Text;
using ProjectLinks.Agent;
using ProjectLinks.Agent.Tests.Documents;

namespace ProjectLinks.Agent.Tests.PathHelpers;

public sealed class FileIoTests : TempFolderTestBase
{
    // ----- ReadAllBytesShared -----

    [Fact]
    public void ReadAllBytesShared_ReturnsTheExactBytes()
    {
        var path = PathFor("data.bin");
        byte[] bytes = [0, 1, 2, 250, 251, 255];
        File.WriteAllBytes(path, bytes);

        Assert.Equal(bytes, FileIo.ReadAllBytesShared(path));
    }

    [Fact]
    public void ReadAllBytesShared_ReturnsEmptyArrayForEmptyFile()
    {
        var path = PathFor("empty.bin");
        File.WriteAllBytes(path, []);

        Assert.Empty(FileIo.ReadAllBytesShared(path));
    }

    [Fact]
    public void ReadAllBytesShared_WorksWhileAnotherHandleHasTheFileOpenForWriting()
    {
        var path = PathFor("open.bin");
        File.WriteAllBytes(path, [1, 2, 3]);

        // Simulates Excel/Word holding the file open.
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite,
            FileShare.ReadWrite | FileShare.Delete);

        Assert.Equal(new byte[] { 1, 2, 3 }, FileIo.ReadAllBytesShared(path));
    }

    [Fact]
    public void ReadAllBytesShared_DoesNotLockTheFileAfterReading()
    {
        var path = PathFor("data.bin");
        File.WriteAllBytes(path, [1, 2, 3]);

        FileIo.ReadAllBytesShared(path);

        File.Delete(path); // would throw if the reader still held a lock
        Assert.False(File.Exists(path));
    }

    [Fact]
    public void ReadAllBytesShared_ThrowsFileNotFoundForMissingFile()
    {
        Assert.Throws<FileNotFoundException>(() => FileIo.ReadAllBytesShared(PathFor("nope.bin")));
    }

    // ----- ReadAllTextShared -----

    [Fact]
    public void ReadAllTextShared_ReadsPlainUtf8()
    {
        var path = PathFor("plain.txt");
        File.WriteAllText(path, "hello", new UTF8Encoding(false));

        Assert.Equal("hello", FileIo.ReadAllTextShared(path));
    }

    [Fact]
    public void ReadAllTextShared_RemovesAUtf8ByteOrderMark()
    {
        var path = PathFor("bom.txt");
        File.WriteAllText(path, "{\"a\":1}", new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        Assert.Equal(0xEF, File.ReadAllBytes(path)[0]); // the BOM really is on disk

        var text = FileIo.ReadAllTextShared(path);

        Assert.Equal("{\"a\":1}", text);
        Assert.DoesNotContain('\uFEFF', text);
    }

    [Fact]
    public void ReadAllTextShared_DecodesUtf16WhenItHasAByteOrderMark()
    {
        var path = PathFor("utf16.txt");
        File.WriteAllBytes(path, [.. Encoding.Unicode.GetPreamble(), .. Encoding.Unicode.GetBytes("hello")]);

        Assert.Equal("hello", FileIo.ReadAllTextShared(path));
    }

    [Fact]
    public void ReadAllTextShared_PreservesNonAsciiCharacters()
    {
        var path = PathFor("unicode.txt");
        File.WriteAllText(path, "café ✓ 日本語", new UTF8Encoding(false));

        Assert.Equal("café ✓ 日本語", FileIo.ReadAllTextShared(path));
    }

    [Fact]
    public void ReadAllTextShared_ReturnsEmptyStringForEmptyFile()
    {
        var path = PathFor("empty.txt");
        File.WriteAllText(path, "");

        Assert.Equal("", FileIo.ReadAllTextShared(path));
    }

    [Fact]
    public void ReadAllTextShared_WorksWhileAnotherHandleHasTheFileOpen()
    {
        var path = PathFor("open.txt");
        File.WriteAllText(path, "hello");
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);

        Assert.Equal("hello", FileIo.ReadAllTextShared(path));
    }
}