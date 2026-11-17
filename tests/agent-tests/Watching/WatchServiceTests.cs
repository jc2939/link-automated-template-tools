using ProjectLinks.Agent;

namespace ProjectLinks.Agent.Tests.Watching;

public class WatchServiceTests
{
    [Theory]
    [InlineData("Report.docx", true)]
    [InlineData("Workbook.xlsx", true)]
    [InlineData("Workbook.xlsm", true)]
    [InlineData("Presentation.pptx", true)]
    [InlineData(".office-links.json", true)]
    [InlineData("office-links.json", true)]
    [InlineData("REPORT.XLSX", true)]
    [InlineData("Report.docx.tmp", false)]
    [InlineData("Report.docx.bak", false)]
    [InlineData("~$Report.docx", false)]
    [InlineData("notes.txt", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void IsRelevantChange_ReturnsExpectedResult(string? fileName, bool expected)
    {
        Assert.Equal(expected, WatchService.IsRelevantChange(fileName));
    }
}
