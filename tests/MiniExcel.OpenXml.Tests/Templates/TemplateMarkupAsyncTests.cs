using ClosedXML.Excel;
using MiniExcelLib.OpenXml.Tests.Utils;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Templates;

/// <summary>
/// Smoke tests for the asynchronous entry points of <see cref="TemplateMarkupTests"/> (issue #1088). The sync methods are
/// generated from the async ones, so the cases are not repeated here.
/// </summary>
public class TemplateMarkupAsyncTests
{
    private readonly OpenXmlTemplater _templater = MiniExcelV2.Templaters.GetOpenXmlTemplater();
    private readonly OpenXmlImporter _importer = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlExporter _exporter = MiniExcelV2.Exporters.GetOpenXmlExporter();

    private static MemoryStream NewTemplate(Action<IXLWorksheet> build)
    {
        var template = new MemoryStream();
        using var wb = new XLWorkbook();
        build(wb.AddWorksheet("Sheet1"));
        wb.SaveAs(template);
        return template;
    }

    private static XLWorkbook Open(Stream xlsx)
    {
        xlsx.Seek(0, SeekOrigin.Begin);
        return new XLWorkbook(xlsx);
    }

    [Fact]
    public async Task CollectionRows_AreWrittenAsCompactMarkup()
    {
        // Breaks if: the text of a row keeps the xmlns that XLinq adds to every cell, or the indentation it adds inside them.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{title}}";
            ws.Cell("A2").Value = "Name";
            ws.Cell("B2").Value = "Qty";
            ws.Cell("C2").Value = "Note";
            ws.Cell("A3").Value = "{{items.name}}";
            ws.Cell("B3").Value = "{{items.qty}}";
            ws.Cell("C3").Value = "{{items.note}}";
        });

        var items = Enumerable.Range(0, 20).Select(i => new { name = $"item-{i}", qty = i, note = $"note {i}" }).ToList();
        using var filled = new MemoryStream();
        await _templater.FillTemplateAsync(filled, template, new Dictionary<string, object?> { ["title"] = "Report", ["items"] = items });

        // 1 title + 3 headers + 20 rows of 3 cells
        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 64);

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal("Report", sheet.Cell("A1").GetString());
        Assert.Equal("item-0", sheet.Cell("A3").GetString());
        Assert.Equal(0, sheet.Cell("B3").GetDouble());
        Assert.Equal("item-19", sheet.Cell("A22").GetString());
        Assert.Equal(19, sheet.Cell("B22").GetDouble());
        Assert.Equal("note 19", sheet.Cell("C22").GetString());
    }

    [Fact]
    public async Task MergeSameCells_OnWorksheetWithPrefix_IsWrittenAsCompactMarkup()
    {
        // Breaks if: a sheet written by MiniExcel itself (its elements use the x: prefix) is rewritten with a declaration
        // on its cells or on the autoFilter.
        using var exported = AutoDeletingPath.Create();
        await _exporter.ExportAsync(exported.ToString(), new[]
        {
            new { A = "1", B = "x" },
            new { A = "1", B = "y" },
            new { A = "2", B = "z" },
        });

        using var merged = AutoDeletingPath.Create();
        await _templater.MergeSameCellsAsync(merged.ToString(), exported.ToString());

        // 2 headers + 3 rows of 2 cells
        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(merged.ToString()), minimumCells: 8);

        var rows = await _importer.QueryAsync(merged.ToString()).ToListAsync();
        Assert.Equal(4, rows.Count);
        Assert.Equal("1", rows[1].A);
        Assert.Equal("x", rows[1].B);
        Assert.Equal("2", rows[3].A);
        Assert.Equal("z", rows[3].B);
    }
}
