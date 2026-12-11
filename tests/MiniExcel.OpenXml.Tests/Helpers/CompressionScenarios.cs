using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Helpers;

/// <summary>The four ways the exporter writes a zip archive.</summary>
public enum CompressionScenario
{
    /// <summary>A new file (zip archive in create mode).</summary>
    Export,
    /// <summary>A new file in fast mode (zip archive in update mode).</summary>
    ExportFastMode,
    /// <summary>A second sheet added to an existing file (zip archive in update mode).</summary>
    InsertSheet,
    /// <summary>A copy of an existing file with a second sheet added (two archives, copying entries).</summary>
    CopyAndAddSheet
}

internal static class CompressionScenarios
{
    private static readonly OpenXmlExporter Exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();

    public static IEnumerable<CompressionScenario> All => Enum.GetValues<CompressionScenario>();

    /// <summary>
    /// Runs <paramref name="scenario"/> and returns the zip file it wrote.
    /// The data has a picture and the shared strings are on, so that the writer creates every kind of part:
    /// worksheet, styles, shared strings, drawing, relationships, media, workbook and content types.
    /// </summary>
    public static async Task<byte[]> RunAsync(CompressionScenario scenario, bool useAsync, Action<OpenXmlConfiguration>? configure = null)
    {
        OpenXmlConfiguration CreateConfiguration(bool fastMode)
        {
            var configuration = new OpenXmlConfiguration { FastMode = fastMode, StringStorageMode = StringStorageMode.Shared };
            configure?.Invoke(configuration);
            return configuration;
        }

        // CopyAndAddSheet starts from a file written with the defaults, because it recompresses every part it copies,
        // so a part that is not at the level under test is easy to tell from one that is.
        // InsertSheet starts from a file at the level under test, because it keeps the parts it does not rewrite as they are.
        async Task<MemoryStream> CreateBaseFileAsync(bool fastMode, bool atTheLevelUnderTest)
        {
            var stream = new MemoryStream();
            var configuration = atTheLevelUnderTest
                ? CreateConfiguration(fastMode)
                : new OpenXmlConfiguration { FastMode = fastMode, StringStorageMode = StringStorageMode.Shared };
            await ExportAsync(stream, "First", configuration).ConfigureAwait(false);
            return stream;
        }

        async Task ExportAsync(Stream stream, string sheetName, OpenXmlConfiguration configuration)
        {
            if (useAsync)
                await Exporter.ExportAsync(stream, Rows(), sheetName: sheetName, configuration: configuration).ConfigureAwait(false);
            else
                Exporter.Export(stream, Rows(), sheetName: sheetName, configuration: configuration);
        }

        switch (scenario)
        {
            case CompressionScenario.Export:
            {
                using var stream = new MemoryStream();
                await ExportAsync(stream, "Sheet1", CreateConfiguration(fastMode: false)).ConfigureAwait(false);
                return stream.ToArray();
            }
            case CompressionScenario.ExportFastMode:
            {
                using var stream = new MemoryStream();
                await ExportAsync(stream, "Sheet1", CreateConfiguration(fastMode: true)).ConfigureAwait(false);
                return stream.ToArray();
            }
            case CompressionScenario.InsertSheet:
            {
                using var stream = await CreateBaseFileAsync(fastMode: true, atTheLevelUnderTest: true).ConfigureAwait(false);
                if (useAsync)
                    await Exporter.InsertSheetAsync(stream, Rows(), "Second", configuration: CreateConfiguration(fastMode: true)).ConfigureAwait(false);
                else
                    Exporter.InsertSheet(stream, Rows(), "Second", configuration: CreateConfiguration(fastMode: true));
                return stream.ToArray();
            }
            case CompressionScenario.CopyAndAddSheet:
            {
                using var input = await CreateBaseFileAsync(fastMode: false, atTheLevelUnderTest: false).ConfigureAwait(false);
                input.Position = 0;
                using var output = new MemoryStream();
                if (useAsync)
                    await Exporter.CopyAndAddSheetAsync(input, output, Rows(), "Second", configuration: CreateConfiguration(fastMode: false)).ConfigureAwait(false);
                else
                    Exporter.CopyAndAddSheet(input, output, Rows(), "Second", configuration: CreateConfiguration(fastMode: false));
                return output.ToArray();
            }
            default:
                throw new ArgumentOutOfRangeException(nameof(scenario), scenario, null);
        }
    }

    private static IEnumerable<CompressionRow> Rows()
    {
        var picture = File.ReadAllBytes(PathHelper.GetFile("images/github_logo.png"));
        for (var i = 1; i <= 20; i++)
            yield return new CompressionRow { Id = i, Name = $"Name {i}", Picture = picture };
    }

    public class CompressionRow
    {
        public int Id { get; set; }
        public string Name { get; set; } = "";
        public byte[]? Picture { get; set; }
    }
}
