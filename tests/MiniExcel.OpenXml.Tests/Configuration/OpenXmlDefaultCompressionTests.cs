using MiniExcelLib.OpenXml.Tests.Helpers;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Configuration;

/// <summary>
/// Characterization of the compression the library used before <c>OpenXmlConfiguration.CompressionLevel</c> existed
/// (#1087): the exporter writes every part with <see cref="CompressionLevel.Fastest"/>, the templater with
/// <see cref="CompressionLevel.Optimal"/>. These tests use no new API, so they must pass before and after the change.
/// </summary>
public class OpenXmlDefaultCompressionTests
{
    public static TheoryData<CompressionScenario, bool> ScenariosSyncAndAsync()
    {
        var data = new TheoryData<CompressionScenario, bool>();
        foreach (var scenario in CompressionScenarios.All)
        {
            data.Add(scenario, false);
            data.Add(scenario, true);
        }
        return data;
    }

    [Theory]
    [MemberData(nameof(ScenariosSyncAndAsync))]
    public async Task Exporter_WritesEveryPartWithFastest_ByDefault(CompressionScenario scenario, bool useAsync)
    {
        var zip = await CompressionScenarios.RunAsync(scenario, useAsync);

        ZipEntryCompression.AssertAllCompressedAs(zip, CompressionLevel.Fastest);
    }

    [Theory]
    [MemberData(nameof(ScenariosSyncAndAsync))]
    public async Task Scenarios_WriteEveryKindOfPart(CompressionScenario scenario, bool useAsync)
    {
        var zip = await CompressionScenarios.RunAsync(scenario, useAsync);

        var names = ZipEntryCompression.Read(zip).Keys.ToList();
        Assert.Contains("_rels/.rels", names);
        Assert.Contains("[Content_Types].xml", names);
        Assert.Contains("xl/workbook.xml", names);
        Assert.Contains("xl/styles.xml", names);
        Assert.Contains("xl/sharedStrings.xml", names);
        Assert.Contains(names, n => n.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal));
        Assert.Contains(names, n => n.StartsWith("xl/drawings/", StringComparison.Ordinal));
        Assert.Contains(names, n => n.StartsWith("xl/media/", StringComparison.Ordinal));
        Assert.Contains(names, n => n.StartsWith("xl/_rels/", StringComparison.Ordinal));
    }

    [Fact]
    public void Templater_WritesWithOptimal_ByDefault()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx");
        var value = new { employees = new[] { new { name = "Jack", department = "HR" }, new { name = "Mike", department = "IT" } } };

        using var stream = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(stream, templatePath, value);

        ZipEntryCompression.AssertAllCompressedAs(stream.ToArray(), CompressionLevel.Optimal);
    }
}
