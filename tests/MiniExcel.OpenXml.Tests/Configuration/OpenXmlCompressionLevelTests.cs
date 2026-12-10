using MiniExcelLib.OpenXml.Tests.Helpers;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Configuration;

/// <summary>
/// <c>OpenXmlConfiguration.CompressionLevel</c> (#1087): the level every part written by the exporter is compressed with.
/// </summary>
public class OpenXmlCompressionLevelTests
{
    private static readonly CompressionLevel[] Levels =
        [CompressionLevel.NoCompression, CompressionLevel.Fastest, CompressionLevel.Optimal, CompressionLevel.SmallestSize];

    public static TheoryData<CompressionScenario, CompressionLevel, bool> ScenariosLevelsSyncAndAsync()
    {
        var data = new TheoryData<CompressionScenario, CompressionLevel, bool>();
        foreach (var scenario in CompressionScenarios.All)
        foreach (var level in Levels)
        {
            data.Add(scenario, level, false);
            data.Add(scenario, level, true);
        }
        return data;
    }

    public static TheoryData<CompressionLevel> AllLevels()
    {
        var data = new TheoryData<CompressionLevel>();
        foreach (var level in Levels)
            data.Add(level);
        return data;
    }

    [Fact]
    public void CompressionLevel_IsFastest_ByDefault()
    {
        Assert.Equal(CompressionLevel.Fastest, new OpenXmlConfiguration().CompressionLevel);
    }

    [Theory]
    [MemberData(nameof(AllLevels))]
    public void CompressionLevel_AcceptsEveryLevelOfTheRuntime(CompressionLevel level)
    {
        var configuration = new OpenXmlConfiguration { CompressionLevel = level };

        Assert.Equal(level, configuration.CompressionLevel);
    }

    [Fact]
    public void CompressionLevel_RejectsAValueThatIsNotALevel()
    {
        var exception = Assert.Throws<ArgumentOutOfRangeException>(() => new OpenXmlConfiguration { CompressionLevel = (CompressionLevel)42 });

        Assert.Equal("value", exception.ParamName);
    }

    [Fact]
    public void CompressionLevel_KeepsItsPreviousValue_WhenAnInvalidOneIsRejected()
    {
        var configuration = new OpenXmlConfiguration { CompressionLevel = CompressionLevel.Optimal };

        Assert.Throws<ArgumentOutOfRangeException>(() => configuration.CompressionLevel = (CompressionLevel)42);

        Assert.Equal(CompressionLevel.Optimal, configuration.CompressionLevel);
    }

    /// <remarks>
    /// Every part must be at the configured level, so that a call site of the writer that still hardcodes a level is caught.
    /// NoCompression is told apart by the compression method on every runtime; the other levels are told apart by the
    /// level bits, which System.IO.Compression only records from .NET 9 on.
    /// </remarks>
    [Theory]
    [MemberData(nameof(ScenariosLevelsSyncAndAsync))]
    public async Task Exporter_WritesEveryPartWithTheConfiguredLevel(CompressionScenario scenario, CompressionLevel level, bool useAsync)
    {
        var zip = await CompressionScenarios.RunAsync(scenario, useAsync, configuration => configuration.CompressionLevel = level);

        ZipEntryCompression.AssertAllCompressedAs(zip, level);
    }

    [Fact]
    public void NoCompression_StoresTheEntriesAsTheyAre()
    {
        var zip = CompressionScenarios.RunAsync(CompressionScenario.Export, useAsync: false,
            configuration => configuration.CompressionLevel = CompressionLevel.NoCompression).GetAwaiter().GetResult();

        using var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read);
        Assert.All(archive.Entries, entry => Assert.Equal(entry.Length, entry.CompressedLength));
    }

    /// <summary>
    /// InsertSheet writes into the existing file: the parts it creates or replaces get the configured level,
    /// the ones it does not touch (the first sheet here) are not recompressed.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InsertSheet_OnlyCompressesTheParts_ItWrites(bool useAsync)
    {
        var exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();
        var sheet = SampleRows(500).ToList();
        using var stream = new MemoryStream();

        var first = new OpenXmlConfiguration { FastMode = true, CompressionLevel = CompressionLevel.NoCompression };
        var second = new OpenXmlConfiguration { FastMode = true, CompressionLevel = CompressionLevel.Optimal };
        if (useAsync)
        {
            await exporter.ExportAsync(stream, sheet, configuration: first);
            await exporter.InsertSheetAsync(stream, sheet, "Second", configuration: second);
        }
        else
        {
            exporter.Export(stream, sheet, configuration: first);
            exporter.InsertSheet(stream, sheet, "Second", configuration: second);
        }

        var entries = ZipEntryCompression.Read(stream.ToArray());
        var stored = ZipEntryCompression.Probe(CompressionLevel.NoCompression);
        var optimal = ZipEntryCompression.Probe(CompressionLevel.Optimal);
        Assert.Equal(stored, entries["xl/worksheets/sheet1.xml"]);
        Assert.Equal(optimal, entries["xl/worksheets/sheet2.xml"]);
    }

    [Fact]
    public void HigherLevels_MakeASmallerFile_AndNoCompressionMakesTheBiggest()
    {
        var sizes = Levels.ToDictionary(level => level, level => ExportSize(level, rows: 20_000));

        Assert.True(sizes[CompressionLevel.NoCompression] > 2 * sizes[CompressionLevel.Fastest],
            $"NoCompression {sizes[CompressionLevel.NoCompression]} should be more than twice Fastest {sizes[CompressionLevel.Fastest]}");
        Assert.True(sizes[CompressionLevel.Optimal] < 0.95 * sizes[CompressionLevel.Fastest],
            $"Optimal {sizes[CompressionLevel.Optimal]} should be smaller than Fastest {sizes[CompressionLevel.Fastest]}");
        Assert.True(sizes[CompressionLevel.SmallestSize] < 0.95 * sizes[CompressionLevel.Fastest],
            $"SmallestSize {sizes[CompressionLevel.SmallestSize]} should be smaller than Fastest {sizes[CompressionLevel.Fastest]}");
    }

    [Theory]
    [MemberData(nameof(AllLevels))]
    public void Exporter_WritesTheSameData_AtEveryLevel(CompressionLevel level)
    {
        var expected = SampleRows(1_000).ToList();
        using var stream = new MemoryStream();

        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, expected, configuration: new OpenXmlConfiguration { CompressionLevel = level });

        stream.Position = 0;
        var actual = MiniExcelV2.Importers.GetOpenXmlImporter().Query<SampleRow>(stream).ToList();
        Assert.Equal(expected.Select(r => (r.Id, r.Name, r.Amount, r.Created)), actual.Select(r => (r.Id, r.Name, r.Amount, r.Created)));
    }

    /// <summary>
    /// The setting is for the exporter. The templater keeps writing with Optimal, which is what it did before the setting existed.
    /// </summary>
    [Fact]
    public void Templater_IgnoresTheSetting()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx");
        var value = new { employees = new[] { new { name = "Jack", department = "HR" }, new { name = "Mike", department = "IT" } } };

        using var stream = new MemoryStream();
        MiniExcelV2.Templaters.GetOpenXmlTemplater().FillTemplate(stream, templatePath, value,
            new OpenXmlConfiguration { CompressionLevel = CompressionLevel.NoCompression });

        ZipEntryCompression.AssertAllCompressedAs(stream.ToArray(), CompressionLevel.Optimal);
    }

    private static long ExportSize(CompressionLevel level, int rows)
    {
        using var stream = new MemoryStream();
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(stream, SampleRows(rows), configuration: new OpenXmlConfiguration { CompressionLevel = level });
        return stream.Length;
    }

    // Seeded, so every run and every runtime writes the same sheet.
    private static IEnumerable<SampleRow> SampleRows(int count)
    {
        string[] words = ["alpha", "bravo", "charlie", "delta", "echo", "foxtrot", "golf", "hotel", "india", "juliet"];
        var random = new Random(1087);
        for (var i = 1; i <= count; i++)
        {
            yield return new SampleRow
            {
                Id = i,
                Name = $"{words[random.Next(words.Length)]} {words[random.Next(words.Length)]}",
                Amount = Math.Round((decimal)random.NextDouble() * 10_000m, 2),
                Created = new DateTime(2020, 1, 1).AddMinutes(random.Next(0, 3_000_000)),
            };
        }
    }

    public class SampleRow
    {
        public int Id { get; set; }
        public string Name { get; set; } = "";
        public decimal Amount { get; set; }
        public DateTime Created { get; set; }
    }
}
