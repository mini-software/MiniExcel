using System.Xml.Linq;
using ClosedXML.Excel;
using MiniExcelLib.OpenXml.Tests.Utils;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Templates;

/// <summary>
/// The asynchronous entry points of <see cref="TemplateMarkupTests"/>: the rows of a sheet are written as compact markup,
/// the worksheet root declares the namespaces (issue #1088).
/// </summary>
public class TemplateMarkupAsyncTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace X14Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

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
    public async Task ConditionalStatements_ReturnTheBranchThatMatches()
    {
        // Breaks if: the branches of an @if / @elseif / @else cell are no longer found in the text of the row.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}";
            ws.Cell("B1").Value = "@if(score >= 90)\nexcellent\n@elseif(score >= 60)\nPass {{items.name}}\n@else\nfail\n@endif";
        });

        var items = new[]
        {
            new { name = "Jack", score = 95 },
            new { name = "Lisa", score = 70 },
            new { name = "Neo", score = 60 },
            new { name = "Mike", score = 59 },
        };
        using var filled = new MemoryStream();
        await _templater.FillTemplateAsync(filled, template, new { items });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 8);

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal(["excellent", "Pass Lisa", "Pass Neo", "fail"], new[] { "B1", "B2", "B3", "B4" }.Select(a => sheet.Cell(a).GetString().Trim()));
    }

    [Fact]
    public async Task FormulaRows_KeepTheirFormulas_AsCompactMarkup()
    {
        // Breaks if: the rows that hold "$=" formulas are parsed outside the namespace scope of the worksheet, or are
        // written back with a declaration or indentation.
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEnumerableFillWithFormulas.xlsx");
        var employees = new[]
        {
            new { name = "Jack", department = "HR", salary = 90000 },
            new { name = "Lisa", department = "HR", salary = 150000 },
            new { name = "John", department = "HR", salary = 64000 },
            new { name = "Mike", department = "IT", salary = 87000 },
            new { name = "Neo", department = "IT", salary = 98000 },
            new { name = "Joan", department = "IT", salary = 120000 },
        };
        using var path = AutoDeletingPath.Create();
        await _templater.FillTemplateAsync(path.ToString(), templatePath, new { employees });

        using (var output = new XLWorkbook(path.ToString()))
        {
            var sheet = output.Worksheet(1);
            Assert.Equal("SUM(C3:C8)", sheet.Cell("C10").FormulaA1);
            Assert.Equal("AVERAGE(C3:C8)", sheet.Cell("C11").FormulaA1);
            Assert.Equal("SUM(C3:C8) / COUNT(C3:C8)", sheet.Cell("C12").FormulaA1);
            Assert.Equal("MAX(C3:C8) - MIN(C3:C8)", sheet.Cell("C13").FormulaA1);
        }

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 30);
        Assert.All(XDocument.Parse(sheetXml).Descendants(Main + "row"), row => Assert.NotNull(row.Attribute(X14Ac + "dyDescent")));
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
