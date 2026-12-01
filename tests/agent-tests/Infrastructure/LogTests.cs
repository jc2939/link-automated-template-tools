using ProjectLinks.Agent;

namespace ProjectLinks.Agent.Tests.PathHelpers;

public sealed class LogTests
{
    private const string Timestamp = @"^\[\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\] ";

    [Fact]
    public void Info_WritesATimestampedLineToStandardOutput()
    {
        using var capture = new ConsoleCapture();

        Log.Info("hello world");

        Assert.Matches(Timestamp + "hello world", capture.Out.TrimEnd());
        Assert.Equal("", capture.Err);
    }

    [Fact]
    public void Error_WritesATimestampedLineToStandardError()
    {
        using var capture = new ConsoleCapture();

        Log.Error("something broke");

        Assert.Matches(Timestamp + "something broke", capture.Err.TrimEnd());
        Assert.Equal("", capture.Out);
    }
}