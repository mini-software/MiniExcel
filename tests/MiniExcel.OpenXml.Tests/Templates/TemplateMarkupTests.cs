using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using MiniExcelLib.OpenXml.Tests.Utils;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Templates;

/// <summary>
/// The template engine renders the rows of a sheet as text that is written into a worksheet whose root declares the
/// namespaces. The text must be compact markup: a row or a cell does not declare a namespace again and the cells are not
/// indented (issue #1088: it made the sheet of a large report 3.5 times bigger than the one written by other libraries).
/// </summary>
public class TemplateMarkupTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace X14Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
    private static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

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

    private MemoryStream Fill(Stream template, object value)
    {
        var filled = new MemoryStream();
        _templater.FillTemplate(filled, template, value);
        return filled;
    }

    // a copy of a template whose first sheet is rewritten, e.g. to look like the output of another tool
    private static AutoDeletingPath RewriteFirstSheet(string templatePath, Func<string, string> rewrite)
    {
        var copy = AutoDeletingPath.Create();
        File.Copy(templatePath, copy.FilePath);
        SheetHelper.ReplaceFirstSheetXml(copy.FilePath, rewrite(SheetMarkupAssert.ReadSheetXml(copy.FilePath)));
        return copy;
    }

    // ------------------------------------------------ rows rendered from collections and single values

    [Fact]
    public void CollectionRows_AreWrittenAsCompactMarkup()
    {
        // Breaks if: the text of a row keeps the xmlns that XLinq adds to every cell it serializes on its own (the
        // regression this issue reports), or the indentation it adds inside every cell.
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
        using var filled = Fill(template, new Dictionary<string, object?> { ["title"] = "Report", ["items"] = items });

        // 1 title + 3 headers + 20 rows of 3 cells
        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 64);

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal("Report", sheet.Cell("A1").GetString());
        Assert.Equal("item-0", sheet.Cell("A3").GetString());
        Assert.Equal(0, sheet.Cell("B3").GetDouble());
        Assert.Equal("note 0", sheet.Cell("C3").GetString());
        Assert.Equal("item-19", sheet.Cell("A22").GetString());
        Assert.Equal(19, sheet.Cell("B22").GetDouble());
        Assert.Equal("note 19", sheet.Cell("C22").GetString());
    }

    [Fact]
    public void StyledCells_KeepTheirStyle()
    {
        // Breaks if: the attributes of the cells (their style) are lost when the rows are written, for the first row of a
        // collection or for the ones that follow it.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{title}}";
            ws.Cell("A1").Style.Font.Bold = true;
            ws.Cell("A2").Value = "{{items.name}}";
            ws.Cell("A2").Style.Font.Italic = true;
            ws.Cell("B2").Value = "{{items.qty}}";
            ws.Cell("B2").Style.Fill.BackgroundColor = XLColor.Red;
            ws.Cell("B2").Style.NumberFormat.Format = "0.00";
        });

        var items = Enumerable.Range(1, 5).Select(i => new { name = $"item-{i}", qty = i }).ToList();
        using var filled = Fill(template, new Dictionary<string, object?> { ["title"] = "Report", ["items"] = items });

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.True(sheet.Cell("A1").Style.Font.Bold);
        for (var row = 2; row <= 6; row++)
        {
            Assert.True(sheet.Cell($"A{row}").Style.Font.Italic, $"A{row} lost its font");
            Assert.Equal(XLColor.Red, sheet.Cell($"B{row}").Style.Fill.BackgroundColor);
            Assert.Equal("0.00", sheet.Cell($"B{row}").Style.NumberFormat.Format);
            Assert.Equal(row - 1, sheet.Cell($"B{row}").GetDouble());
        }
    }

    [Fact]
    public void ConditionalStatements_ReturnTheBranchThatMatches()
    {
        // Breaks if: the branches of an @if / @elseif / @else cell are no longer found in the text of the row. They are the
        // lines of the text that the author typed in the cell, not the lines of the markup around it.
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
        using var filled = Fill(template, new { items });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 8);

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal(["Jack", "Lisa", "Neo", "Mike"], new[] { "A1", "A2", "A3", "A4" }.Select(a => sheet.Cell(a).GetString()));
        // Jack matches the @if, Lisa and Neo the @elseif and Mike gets the @else
        Assert.Equal(["excellent", "Pass Lisa", "Pass Neo", "fail"], new[] { "B1", "B2", "B3", "B4" }.Select(a => sheet.Cell(a).GetString().Trim()));
    }

    [Fact]
    public void MultiLineCellText_IsKept()
    {
        // Breaks if: the line breaks of a text are lost when the row is written, for a single value or for the values of a
        // collection. (the indentation of the markup must not change what is between <t> and </t>)
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{note}}";
            ws.Cell("A2").Value = "{{items.text}}";
        });

        using var filled = Fill(template, new { note = "line1\nline2", items = new[] { new { text = "a\nb" }, new { text = "c\nd\ne" } } });

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal("line1\nline2", sheet.Cell("A1").GetString().Replace("\r\n", "\n"));
        Assert.Equal("a\nb", sheet.Cell("A2").GetString().Replace("\r\n", "\n"));
        Assert.Equal("c\nd\ne", sheet.Cell("A3").GetString().Replace("\r\n", "\n"));
    }

    [Fact]
    public void SpecialCharactersInValues_AreEscaped()
    {
        // Breaks if: the markup characters of a value are written as they are, for a single value or for the values of a
        // collection, which would make the part invalid or change the value.
        const string text = "a < b & \"c\" > 'd'";

        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{note}}";
            ws.Cell("A2").Value = "{{items.text}}";
        });

        using var filled = Fill(template, new { note = text, items = new[] { new { text } } });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 2);

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal(text, sheet.Cell("A1").GetString());
        Assert.Equal(text, sheet.Cell("A2").GetString());
    }

    [Fact]
    public void ValuesThatContainNamespaceDeclarations_AreWrittenUnchanged()
    {
        // Breaks if: the declarations are taken out of the text of the rows after it is rendered, with a search and replace.
        // A single value ({{note}}) is stored as text by XLinq, which does not escape its quotes, so such a replace would cut
        // the declaration out of the value.
        const string xml = """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">""";

        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{note}}";
            ws.Cell("A2").Value = "Items";
            ws.Cell("A3").Value = "{{items.note}}";
        });

        using var filled = Fill(template, new Dictionary<string, object?>
        {
            ["note"] = xml,
            ["items"] = new[] { new { note = xml }, new { note = xml } }
        });

        using var output = Open(filled);
        var sheet = output.Worksheet(1);
        Assert.Equal(xml, sheet.Cell("A1").GetString());
        Assert.Equal(xml, sheet.Cell("A3").GetString());
        Assert.Equal(xml, sheet.Cell("A4").GetString());
    }

    // ------------------------------------------------ rows that are parsed again after they are rendered

    [Fact]
    public void FormulaRows_KeepTheirFormulas_AsCompactMarkup()
    {
        // Breaks if: the rows that hold "$=" formulas are parsed outside the namespace scope of the worksheet (their cells
        // fall out of the namespace and no formula is written), or are written back with a declaration or indentation.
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
        _templater.FillTemplate(path.ToString(), templatePath, new { employees });

        // the six employees fill rows 3 to 8 and push the four formula rows of the template (rows 5 to 8) down to rows 10 to 13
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

        // the rows, the ones that were written again as well, keep the attribute of the x14ac namespace
        var rows = XDocument.Parse(sheetXml).Descendants(Main + "row").ToList();
        Assert.Equal(13, rows.Count);
        Assert.All(rows, row => Assert.NotNull(row.Attribute(X14Ac + "dyDescent")));
    }

    [Fact]
    public void FormulaRows_InWorksheetThatDeclaresTheRowNamespaceWithAnotherPrefix_AreParsed()
    {
        // Breaks if: the rows with formulas are parsed with a fixed declaration of the x14ac prefix, as they were: a
        // worksheet that declares the namespace of dyDescent with another prefix could not be loaded.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateBasicIEnumerableFillWithFormulas.xlsx"), xml => xml
            .Replace("xmlns:x14ac=", "xmlns:ac=")
            .Replace("x14ac:dyDescent", "ac:dyDescent")
            .Replace("mc:Ignorable=\"x14ac ", "mc:Ignorable=\"ac "));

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
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees });

        using (var output = new XLWorkbook(path.ToString()))
        {
            var sheet = output.Worksheet(1);
            Assert.Equal("SUM(C3:C8)", sheet.Cell("C10").FormulaA1);
            Assert.Equal("MAX(C3:C8) - MIN(C3:C8)", sheet.Cell("C13").FormulaA1);
        }

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 30);
        Assert.All(XDocument.Parse(sheetXml).Descendants(Main + "row"), row => Assert.NotNull(row.Attribute(X14Ac + "dyDescent")));
    }

    [Fact]
    public void CollectionRowsWithImages_KeepTheirImages_AsCompactMarkup()
    {
        // Breaks if: the rows that hold image markers are parsed outside the namespace scope of the worksheet (no cell
        // is found, so no image is written), or are written back with a declaration or indentation.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{Products.Name}}";
            ws.Cell("B1").Value = "{{Products.Image}}";
        });

        var image = File.ReadAllBytes(PathHelper.GetFile("xlsx/Issue327/TestIssue327.png"));
        using var filled = Fill(template, new
        {
            Products = new[]
            {
                new { Name = "A", Image = image },
                new { Name = "B", Image = image },
                new { Name = "C", Image = image },
            }
        });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(filled), minimumCells: 6);

        filled.Seek(0, SeekOrigin.Begin);
        using var zip = new ZipArchive(filled, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(3, zip.Entries.Count(e => e.FullName.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase)));
    }

    [Fact]
    public void MergedRowLists_KeepTheX14AcPrefix_AsCompactMarkup()
    {
        // Breaks if: the extra rows that are written for a merged cell spanning several rows (they are serialized as a
        // whole row) lose the prefix of dyDescent: a row that is serialized without the declarations of the worksheet gets
        // a prefix of its own (p1) and declares it again.
        var templatePath = PathHelper.GetFile("xlsx/TestIssue207_Template_Merge_row_list_rendering_without_merge/template.xlsx");
        var value = new
        {
            project = new[]
            {
                new { name = "P1", content = "c1" },
                new { name = "P2", content = "c2" },
            }
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), templatePath, value);

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 20);
        Assert.DoesNotContain("p1:", sheetXml);

        // every project takes the three rows of the merged cells of the template, and the row that follows the list comes after them;
        // all of them, the extra ones that are written for the merged cells as well, have the attribute of the template rows
        var rows = XDocument.Parse(sheetXml).Descendants(Main + "row").ToList();
        Assert.Equal(7, rows.Count);
        Assert.Equal([1, 2, 3, 4, 5, 6], rows.Take(6).Select(row => (int)row.Attribute("r")!));
        Assert.All(rows, row => Assert.NotNull(row.Attribute(X14Ac + "dyDescent")));

        var cells = _importer.Query(path.ToString()).ToList();
        Assert.Equal("P1", cells[0].A);
        Assert.Equal("c1", cells[0].C);
        Assert.Equal("P2", cells[3].A);
        Assert.Equal("c2", cells[3].C);
    }

    private static Dictionary<string, string> ReadCellTexts(Stream xlsx)
    {
        // loading proves the part is well formed
        var sheet = XDocument.Parse(SheetMarkupAssert.ReadSheetXml(xlsx));
        return sheet.Descendants(Main + "c").ToDictionary(
            c => c.Attribute("r")!.Value,
            c => string.Concat(c.Descendants().Where(e => e.Name == Main + "t" || e.Name == Main + "v").Select(e => e.Value)));
    }

    // a template written by ClosedXML (its worksheet uses the x: prefix) in which one cell is replaced by the given markup
    private static AutoDeletingPath NewTemplateWithCellMarkup(Action<IXLWorksheet> build, string cellReference, string cellMarkup)
    {
        using var xlsx = NewTemplate(build);
        var template = AutoDeletingPath.Create();
        File.WriteAllBytes(template.FilePath, xlsx.ToArray());

        var sheetXml = SheetMarkupAssert.ReadSheetXml(template.FilePath);
        var rewritten = Regex.Replace(sheetXml, $"<x:c r=\"{cellReference}\"[^>]*>.*?</x:c>", _ => cellMarkup);
        Assert.NotEqual(sheetXml, rewritten);
        SheetHelper.ReplaceFirstSheetXml(template.FilePath, rewritten);
        return template;
    }

    [Fact]
    public void UnterminatedPlaceholder_DoesNotSwallowTheCellsAfterIt()
    {
        // Breaks if: "{{items.qty}" (a typo) is matched up to the "}}" of a later cell of the row. The cell with the typo then loses its text and the cell after it is dropped.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}";
            ws.Cell("B1").Value = "{{items.qty}";
            ws.Cell("C1").Value = "{{items.name}}";
        });

        var items = new[] { new { name = "a", qty = 1 }, new { name = "b", qty = 2 } };
        using var filled = Fill(template, new Dictionary<string, object?> { ["items"] = items });

        var cells = ReadCellTexts(filled);
        Assert.Equal(["A1", "A2", "B1", "B2", "C1", "C2"], cells.Keys.Order());
        Assert.Equal("a", cells["A1"]);
        Assert.Equal("{{items.qty}", cells["B1"]);
        Assert.Equal("a", cells["C1"]);
        Assert.Equal("b", cells["A2"]);
        Assert.Equal("", cells["B2"]);
        Assert.Equal("b", cells["C2"]);
    }

    [Fact]
    public void NullItemInACollection_IsFilledLikeBefore()
    {
        // Breaks if: the placeholders of the row of a null item, which are removed on a code path of their own, are found with a pattern that runs over the markup: the cell with the typo takes the cell after it with it. The null item comes first on purpose: the rows after the first one are made from a copy of the template row in which the cells without a "}}" are already emptied, so only the first row still holds the typo.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}";
            ws.Cell("B1").Value = "{{items.qty}";
            ws.Cell("C1").Value = "{{items.name}}";
        });

        var items = new List<Dictionary<string, object?>?>
        {
            null,
            new() { ["name"] = "a", ["qty"] = 1 },
            new() { ["name"] = "b", ["qty"] = 2 },
        };
        using var filled = Fill(template, new Dictionary<string, object?> { ["items"] = items });

        var cells = ReadCellTexts(filled);
        Assert.Equal(["A1", "A2", "A3", "B1", "B2", "B3", "C1", "C2", "C3"], cells.Keys.Order());
        Assert.Equal(["", "a", "b"], new[] { cells["A1"], cells["A2"], cells["A3"] });
        Assert.Equal(["{{items.qty}", "", ""], new[] { cells["B1"], cells["B2"], cells["B3"] });
        Assert.Equal(["", "a", "b"], new[] { cells["C1"], cells["C2"], cells["C3"] });
    }

    [Fact]
    public void NumericCellWithAnUnterminatedPlaceholder_DoesNotSwallowTheCellsAfterIt()
    {
        // Breaks if: the text of a <v> element is not kept apart from the cells after it: the unterminated "{{items.qty}" runs on to the "}}" of the next cell, and the part is not well formed anymore (a <v> that is closed by a </t>).
        using var template = NewTemplateWithCellMarkup(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}";
            ws.Cell("B1").Value = "x";
            ws.Cell("C1").Value = "{{items.name}}";
        }, "B1", "<x:c r=\"B1\"><x:v>{{items.qty}</x:v></x:c>");

        var items = new[] { new { name = "a", qty = 1 }, new { name = "b", qty = 2 } };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new Dictionary<string, object?> { ["items"] = items });

        using var stream = File.OpenRead(path.ToString());
        var cells = ReadCellTexts(stream);
        Assert.Equal(["A1", "A2", "B1", "B2", "C1", "C2"], cells.Keys.Order());
        Assert.Equal("{{items.qty}", cells["B1"]);
        Assert.Equal(["a", "b"], new[] { cells["C1"], cells["C2"] });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NumericCellWithoutAValue_IsWrittenWithoutAnEmptyValueElement(bool rowBindsAnotherPrefix)
    {
        // Breaks if: the <v> of a numeric cell whose value is missing stays, empty (it is not a number): the cleanup does not
        // find it under the prefix that the cells are written with. A prefix that a row binds to the SpreadsheetML namespace
        // must not make the cells use it instead of the default namespace.
        using var template = NewTemplateWithCellMarkup(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}";
            ws.Cell("B1").Value = "x";
        }, "B1", "<x:c r=\"B1\"><x:v>{{items.qty}}</x:v></x:c>");

        if (rowBindsAnotherPrefix)
            SheetHelper.ReplaceFirstSheetXml(template.FilePath, SheetMarkupAssert.ReadSheetXml(template.FilePath).Replace("<x:row ", $"<x:row xmlns:y=\"{Main.NamespaceName}\" "));

        var items = new[]
        {
            new Dictionary<string, object?> { ["name"] = "a", ["qty"] = null },
            new Dictionary<string, object?> { ["name"] = "b", ["qty"] = 2 },
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new Dictionary<string, object?> { ["items"] = items });

        using var stream = File.OpenRead(path.ToString());
        var sheet = XDocument.Parse(SheetMarkupAssert.ReadSheetXml(stream));
        Assert.DoesNotContain(sheet.Descendants(Main + "v"), v => v.Value.Trim().Length == 0);

        var cells = ReadCellTexts(stream);
        Assert.Equal(["A1", "A2", "B1", "B2"], cells.Keys.Order());
        Assert.Equal("", cells["B1"]);
        Assert.Equal("2", cells["B2"]);
    }

    [Fact]
    public void BracesAroundPlaceholders_AreReplacedLikeBefore()
    {
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{items.name}}}";
            ws.Cell("B1").Value = "{{{items.name}}";
            ws.Cell("C1").Value = "x {{items.name}} y {{items.qty}}";
            ws.Cell("D1").Value = "{{items.na}me}}";
            ws.Cell("E1").Value = "{{items.name}}}}";
            ws.Cell("F1").Value = "{{items.name}} and {{items.qty}x}}";
            ws.Cell("G1").Value = "{{items.\nname}}";
        });

        var items = new[] { new { name = "a", qty = 1 }, new { name = "b", qty = 2 } };
        using var filled = Fill(template, new Dictionary<string, object?> { ["items"] = items });

        var cells = ReadCellTexts(filled);
        Assert.Equal(["a}", "b}"], new[] { cells["A1"], cells["A2"] });
        Assert.Equal(["", ""], new[] { cells["B1"], cells["B2"] });
        Assert.Equal(["x a y 1", "x b y 2"], new[] { cells["C1"], cells["C2"] });
        Assert.Equal(["", ""], new[] { cells["D1"], cells["D2"] });
        Assert.Equal(["a}}", "b}}"], new[] { cells["E1"], cells["E2"] });
        Assert.Equal(["a and ", "b and "], new[] { cells["F1"], cells["F2"] });
        Assert.Equal(["{{items.\nname}}", ""], new[] { cells["G1"], cells["G2"] });
    }

    [Fact]
    public void LoneDoubleBrace_DoesNotSwallowTheCellsAfterIt()
    {
        // Breaks if: "{{" in the text of a cell is matched up to the "}}" of a later cell of the row. The markup in between is
        // replaced together with the expression, and the part is left with unbalanced tags (it is not well formed anymore).
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "use {{ to open";
            ws.Cell("B1").Value = "{{items.qty}}";
        });

        var items = new[] { new { qty = 1 }, new { qty = 2 } };
        using var filled = Fill(template, new Dictionary<string, object?> { ["items"] = items });

        var cells = ReadCellTexts(filled);
        Assert.Equal(["A1", "A2", "B1", "B2"], cells.Keys.Order());
        Assert.Equal("use {{ to open", cells["A1"]);
        Assert.Equal("1", cells["B1"]);
        Assert.Equal("2", cells["B2"]);
    }

    [Fact]
    public void PlaceholderSplitOverTextRuns_IsNotReplacedAcrossTheRuns()
    {
        // Breaks if: an expression that starts in one run of an inline rich text cell is matched to its end in the next run,
        // and the markup between the two is replaced together with it: the text of the cell is lost.
        using var template = NewTemplateWithCellMarkup(ws =>
        {
            ws.Cell("A1").Value = "to be replaced";
            ws.Cell("B1").Value = "{{items.name}}";
        }, "A1", "<x:c r=\"A1\" t=\"inlineStr\"><x:is><x:r><x:t>{{items.</x:t></x:r><x:r><x:t>name}}</x:t></x:r></x:is></x:c>");

        var items = new[] { new { name = "a" }, new { name = "b" } };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new Dictionary<string, object?> { ["items"] = items });

        using var stream = File.OpenRead(path.ToString());
        var cells = ReadCellTexts(stream);
        Assert.Equal("{{items.name}}", cells["A1"]);
        Assert.Equal("a", cells["B1"]);
        Assert.Equal("b", cells["B2"]);
    }


    [Fact]
    public void NamespacePrefixedTemplate_IsWrittenAsCompactMarkup()
    {
        // Breaks if: a worksheet whose elements use the x: prefix is rendered with the declaration of the default
        // namespace on its cells.
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplexWithNamespacePrefix.xlsx");
        var value = new
        {
            title = "FooCompany",
            managers = new[]
            {
                new { name = "Jack", department = "HR" },
                new { name = "Loan", department = "IT" }
            },
            employees = new[]
            {
                new { name = "Wade", department = "HR" },
                new { name = "Felix", department = "HR" },
                new { name = "Eric", department = "IT" },
                new { name = "Keaton", department = "IT" }
            }
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), templatePath, value);

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(path.ToString()), minimumCells: 15);

        var rows = _importer.Query(path.ToString()).ToList();
        Assert.Equal(9, rows.Count);
        Assert.Equal("FooCompany", rows[0].A);
        Assert.Equal("Jack", rows[2].B);
        Assert.Equal("HR", rows[2].C);
        Assert.Equal("Keaton", rows[8].B);
        Assert.Equal("IT", rows[8].C);
    }

    [Fact]
    public void WorksheetRoot_DeclaresEachNamespaceOnce()
    {
        // Breaks if: the attributes of the root are written in the order of the template. In a worksheet written by
        // ClosedXML mc:Ignorable comes before the declaration of mc, and the writer gives the attribute a prefix of its own
        // (p3) next to the declared one.
        using var template = NewTemplate(ws => ws.Cell("A1").Value = "{{name}}");
        using var filled = Fill(template, new Dictionary<string, object?> { ["name"] = "Jack" });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(filled);
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 1);
        Assert.Contains("mc:Ignorable=\"x14ac\"", sheetXml);
        Assert.DoesNotContain("p3:", sheetXml);
    }

    [Fact]
    public void DeclarationsOfTheTemplate_AreNotCopiedToTheRowsAndCells()
    {
        // Breaks if: the declarations that a template carries on its own rows and cells (written by other tools) are
        // copied to the rows that are written from it.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx"),
            xml => Regex.Replace(xml, "<(row|c) ", m => $"<{m.Groups[1].Value} xmlns=\"{Main.NamespaceName}\" "));
        Assert.Contains("<c xmlns=", SheetMarkupAssert.ReadSheetXml(template.FilePath));
        Assert.Contains("<row xmlns=", SheetMarkupAssert.ReadSheetXml(template.FilePath));

        var employees = new[]
        {
            new { name = "Jack", department = "HR" },
            new { name = "Lisa", department = "HR" },
            new { name = "Neo", department = "IT" },
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(path.ToString()), minimumCells: 8);

        using var output = new XLWorkbook(path.ToString());
        var sheet = output.Worksheet(1);
        Assert.Equal("Jack", sheet.Cell("A2").GetString());
        Assert.Equal("Neo", sheet.Cell("A4").GetString());
        Assert.Equal("IT", sheet.Cell("B4").GetString());
    }

    [Fact]
    public void PrefixDeclarationsOfTheTemplate_AreNotCopiedToTheRows()
    {
        // Breaks if: a prefix that a template declares on its rows, while the root of its worksheet declares it already
        // (x14ac here), is copied to each row that is written from it.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx"),
            xml => xml.Replace("<row ", "<row xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" "));
        Assert.Contains("<row xmlns:x14ac=", SheetMarkupAssert.ReadSheetXml(template.FilePath));

        var employees = new[]
        {
            new { name = "Jack", department = "HR" },
            new { name = "Lisa", department = "HR" },
            new { name = "Neo", department = "IT" },
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees });

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(path.ToString()), minimumCells: 8);

        using var output = new XLWorkbook(path.ToString());
        var sheet = output.Worksheet(1);
        Assert.Equal("Jack", sheet.Cell("A2").GetString());
        Assert.Equal("IT", sheet.Cell("B4").GetString());
    }

    [Fact]
    public void RowThatDeclaresThePrefixR_KeepsItsCellsWellFormed()
    {
        // Breaks if: a declaration of the prefix r on a row is left out when the row is written, together with the row index (the
        // attribute r, which is written on its own). The cells of the row use that prefix, and the part is not well formed
        // anymore ('r' is an undeclared prefix). Before the markup was compact each cell carried its own declaration.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx"), xml =>
        {
            xml = xml.Replace(" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"", "");
            xml = xml.Replace("<row ", $"<row xmlns:r=\"{Main.NamespaceName}\" ");
            xml = xml.Replace("<c ", "<r:c ").Replace("</c>", "</r:c>");
            return xml.Replace("<v>", "<r:v>").Replace("</v>", "</r:v>");
        });

        // the worksheet has no other binding of the prefix r
        var templateXml = SheetMarkupAssert.ReadSheetXml(template.FilePath);
        Assert.DoesNotContain("officeDocument/2006/relationships", templateXml);
        Assert.Contains("<row xmlns:r=", templateXml);

        var employees = new[]
        {
            new { name = "Jack", department = "HR" },
            new { name = "Lisa", department = "HR" },
            new { name = "Neo", department = "IT" },
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees });

        // loading each worksheet part proves that it is well formed
        AssertElementsAreInSpreadsheetNamespace(path.ToString(), "row", "c");

        using var output = new XLWorkbook(path.ToString());
        var sheet = output.Worksheet(1);
        Assert.Equal("Jack", sheet.Cell("A2").GetString());
        Assert.Equal("IT", sheet.Cell("B4").GetString());
    }

    // the value of an attribute as it is written in the markup, and as the parser reads it
    private const string EncodedAttributeValue = "a&amp;b&quot;c&#xA;";
    private const string DecodedAttributeValue = "a&b\"c\n";

    // the prefix foo is declared by the worksheet, by its sheetData or by each of its rows; the rows get the attributes
    private static string DeclareFoo(string xml, string declaredBy, string rowAttributes) => declaredBy switch
    {
        "worksheet" => xml.Replace("<worksheet ", "<worksheet xmlns:foo=\"urn:foo\" ").Replace("<row ", $"<row {rowAttributes} "),
        "sheetData" => xml.Replace("<sheetData>", "<sheetData xmlns:foo=\"urn:foo\">").Replace("<row ", $"<row {rowAttributes} "),
        _ => xml.Replace("<row ", $"<row xmlns:foo=\"urn:foo\" {rowAttributes} "),
    };

    [Theory]
    [InlineData("worksheet")]
    [InlineData("sheetData")]
    [InlineData("row")]
    public void RowAttributesOfAnotherNamespace_KeepTheirNamespaceTheirValueAndTheRowIndex(string declaredBy)
    {
        // Breaks if: the attributes of a row are written as text with their value as the parser decoded it (a value with &
        // or " is not well formed anymore), or the attribute r of another namespace is dropped, or taken for the row index.
        var foo = XNamespace.Get("urn:foo");
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx"),
            xml => DeclareFoo(xml, declaredBy, $"foo:r=\"{EncodedAttributeValue}\" foo:bar=\"{EncodedAttributeValue}\""));

        // the template is well formed, and each of its rows has the attributes that the test is about next to the row index
        var templateRows = XDocument.Parse(SheetMarkupAssert.ReadSheetXml(template.FilePath)).Descendants(Main + "row").ToList();
        Assert.Equal([1, 2], templateRows.Select(row => (int)row.Attribute("r")!));
        Assert.All(templateRows, row =>
        {
            Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "r"));
            Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "bar"));
        });

        var employees = new[]
        {
            new { name = "Jack", department = "HR" },
            new { name = "Lisa", department = "HR" },
            new { name = "Neo", department = "IT" },
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 8);

        // loading the part proves that it is well formed
        var rows = XDocument.Parse(sheetXml).Descendants(Main + "row").ToList();
        Assert.Equal([1, 2, 3, 4], rows.Select(row => (int)row.Attribute("r")!));
        Assert.All(rows, row =>
        {
            Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "r"));
            Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "bar"));
        });

        using var output = new XLWorkbook(path.ToString());
        var sheet = output.Worksheet(1);
        Assert.Equal("Jack", sheet.Cell("A2").GetString());
        Assert.Equal("Lisa", sheet.Cell("A3").GetString());
        Assert.Equal("Neo", sheet.Cell("A4").GetString());
        Assert.Equal("IT", sheet.Cell("B4").GetString());
    }

    [Theory]
    [InlineData("xlsx/TestTemplateBasicIEmumerableFill.xlsx", "sheetData", false)]
    [InlineData("xlsx/TestTemplateBasicIEmumerableFill.xlsx", "row", false)]
    [InlineData("xlsx/TestTemplateBasicIEnumerableFillWithFormulas.xlsx", "sheetData", true)]
    [InlineData("xlsx/TestTemplateBasicIEnumerableFillWithFormulas.xlsx", "row", true)]
    public void RowAttributeBoundToAnotherPrefixThanTheWorksheet_IsWrittenWithAPrefixThatIsDeclared(string fixture, string declaredBy, bool withFormulas)
    {
        // Breaks if: the prefix of an attribute is taken from the template row, whose ancestors are not the ones of the output:
        // the sheetData of the template binds the namespace of dyDescent to q, the worksheet to x14ac, and a row that is written
        // with q: under a <sheetData> that does not declare it is not well formed (an undeclared prefix).
        using var template = RewriteFirstSheet(PathHelper.GetFile(fixture), xml =>
        {
            xml = declaredBy == "sheetData"
                ? xml.Replace("<sheetData>", $"<sheetData xmlns:q=\"{X14Ac.NamespaceName}\">")
                : xml.Replace("<row ", $"<row xmlns:q=\"{X14Ac.NamespaceName}\" ");

            // the rows use q, the other elements of the worksheet (sheetFormatPr) keep x14ac
            return Regex.Replace(xml, "(<row [^>]*?)x14ac:dyDescent=\"[^\"]*\"", "$1q:dyDescent=\"0.25\"");
        });

        // the template is well formed, the worksheet and the rows bind the namespace to different prefixes, and the rows have the attribute
        var templateXml = SheetMarkupAssert.ReadSheetXml(template.FilePath);
        Assert.Contains("xmlns:x14ac=", templateXml);
        Assert.Matches("<sheetFormatPr[^>]*x14ac:dyDescent", templateXml);
        var templateRows = XDocument.Parse(templateXml).Descendants(Main + "row").ToList();
        Assert.NotEmpty(templateRows);
        Assert.All(templateRows, row => Assert.Equal("0.25", (string?)row.Attribute(X14Ac + "dyDescent")));
        Assert.All(templateRows, row => Assert.Equal("q", row.GetPrefixOfNamespace(X14Ac)));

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
        _templater.FillTemplate(path.ToString(), template.FilePath, new { employees = withFormulas ? employees : employees[3..] });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 8);

        // loading the part proves that it is well formed; the prefix that is written is not the point, its namespace is
        var rows = XDocument.Parse(sheetXml).Descendants(Main + "row").ToList();
        Assert.Equal(withFormulas ? 13 : 4, rows.Count);
        Assert.All(rows, row => Assert.Equal("0.25", (string?)row.Attribute(X14Ac + "dyDescent")));

        using var output = new XLWorkbook(path.ToString());
        var sheet = output.Worksheet(1);
        if (withFormulas)
        {
            // the rows with formulas are parsed again after they are rendered
            Assert.Equal("Jack", sheet.Cell("A3").GetString());
            Assert.Equal("SUM(C3:C8)", sheet.Cell("C10").FormulaA1);
            Assert.Equal("MAX(C3:C8) - MIN(C3:C8)", sheet.Cell("C13").FormulaA1);
        }
        else
        {
            Assert.Equal("Mike", sheet.Cell("A2").GetString());
            Assert.Equal("Joan", sheet.Cell("A4").GetString());
            Assert.Equal("IT", sheet.Cell("B4").GetString());
        }
    }

    [Fact]
    public void RowsWrittenForAMergedCell_KeepTheAttributesOfTheTemplateRow()
    {
        // Breaks if: the extra rows that are written for a merged cell spanning several rows are not written with the start tag
        // of the row they come from: its attributes (namespaces, escaped values) differ from the ones of the first row.
        var foo = XNamespace.Get("urn:foo");
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestIssue207_Template_Merge_row_list_rendering_without_merge/template.xlsx"),
            xml => xml.Replace("<row ", $"<row xmlns:foo=\"urn:foo\" foo:bar=\"{EncodedAttributeValue}\" "));
        Assert.All(XDocument.Parse(SheetMarkupAssert.ReadSheetXml(template.FilePath)).Descendants(Main + "row"),
            row => Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "bar")));

        var value = new
        {
            project = new[]
            {
                new { name = "P1", content = "c1" },
                new { name = "P2", content = "c2" },
            }
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, value);

        var sheetXml = SheetMarkupAssert.ReadSheetXml(path.ToString());
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 20);

        var rows = XDocument.Parse(sheetXml).Descendants(Main + "row").ToList();
        Assert.Equal(7, rows.Count);
        Assert.Equal([1, 2, 3, 4, 5, 6], rows.Take(6).Select(row => (int)row.Attribute("r")!));
        Assert.All(rows, row =>
        {
            Assert.Equal(DecodedAttributeValue, (string?)row.Attribute(foo + "bar"));
            Assert.NotNull(row.Attribute(X14Ac + "dyDescent"));
        });

        var cells = _importer.Query(path.ToString()).ToList();
        Assert.Equal("P1", cells[0].A);
        Assert.Equal("c1", cells[0].C);
        Assert.Equal("P2", cells[3].A);
        Assert.Equal("c2", cells[3].C);
    }

    [Fact]
    public void RowThatUndeclaresTheDefaultNamespace_KeepsItsCellsInTheSpreadsheetNamespace()
    {
        // Breaks if: the cells of a row are serialized without the declarations of the row. A cell that declares the SpreadsheetML namespace again loses the declaration as a repeat of the one of the worksheet, and moves out of it.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateComplexWithNamespacePrefix.xlsx"), xml =>
        {
            xml = xml.Replace("<x:row ", "<x:row xmlns=\"\" ");
            xml = xml.Replace("<x:c ", $"<c xmlns=\"{Main.NamespaceName}\" ");
            return xml.Replace("</x:c>", "</c>");
        });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(template.FilePath);
        Assert.Contains("<x:row xmlns=\"\"", sheetXml);
        Assert.Contains($"<c xmlns=\"{Main.NamespaceName}\"", sheetXml);

        using var path = AutoDeletingPath.Create();
        _templater.MergeSameCells(path.ToString(), template.FilePath);

        AssertElementsAreInSpreadsheetNamespace(path.ToString(), "row", "c");
    }

    [Fact]
    public void CollectionRowsThatUndeclareTheDefaultNamespace_KeepTheirCellsInTheSpreadsheetNamespace()
    {
        // Breaks if: the content of the rows after the first one, which is serialized apart from the row, is serialized
        // without the declarations of the row. The cell declares the SpreadsheetML namespace again, the declaration is
        // dropped as a repeat of the one of the worksheet, and the cell moves out of the namespace.
        using var template = RewriteFirstSheet(PathHelper.GetFile("xlsx/TestTemplateComplexWithNamespacePrefix.xlsx"), xml =>
        {
            xml = xml.Replace("<x:row ", "<x:row xmlns=\"\" ");
            xml = xml.Replace("<x:c ", $"<c xmlns=\"{Main.NamespaceName}\" ");
            return xml.Replace("</x:c>", "</c>");
        });

        var value = new
        {
            title = "FooCompany",
            managers = new[]
            {
                new { name = "Jack", department = "HR" },
                new { name = "Loan", department = "IT" }
            },
            employees = new[]
            {
                new { name = "Wade", department = "HR" },
                new { name = "Felix", department = "HR" },
                new { name = "Eric", department = "IT" },
                new { name = "Keaton", department = "IT" }
            }
        };
        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template.FilePath, value);

        // the row declares xmlns="" as well: it stays in the namespace through a prefix that its start tag declares
        AssertElementsAreInSpreadsheetNamespace(path.ToString(), "sheetData", "row", "c");

        // every item has a row of its own: the rows after the first one are the ones this test is about
        var rows = _importer.Query(path.ToString()).ToList();
        Assert.Equal(9, rows.Count);
        Assert.Equal("Loan", rows[3].B);
        Assert.Equal("IT", rows[3].C);
        Assert.Equal("Keaton", rows[8].B);
        Assert.Equal("IT", rows[8].C);
    }

    // the template has more than one sheet: check each worksheet part that was written
    private static void AssertElementsAreInSpreadsheetNamespace(string xlsxPath, params string[] localNames)
    {
        using var zip = ZipFile.OpenRead(xlsxPath);
        var sheets = zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal)).ToList();
        Assert.NotEmpty(sheets);
        foreach (var sheet in sheets)
        {
            using var reader = new StreamReader(sheet.Open());
            var elements = XDocument.Parse(reader.ReadToEnd()).Descendants().Where(e => localNames.Contains(e.Name.LocalName)).ToList();
            Assert.NotEmpty(elements);
            Assert.All(elements, e => Assert.True(e.Name.Namespace == Main, $"{sheet.FullName}: <{e.Name.LocalName} r=\"{e.Attribute("r")?.Value}\"> is in the namespace '{e.Name.NamespaceName}'"));
        }
    }

    [Fact]
    public void ElementsWrittenAfterTheRows_AreWrittenAsCompactMarkup()
    {
        // Breaks if: autoFilter and phoneticPr, which are written after the rows, are serialized on their own: they
        // declare the namespaces they use again (the SpreadsheetML one, and the revision one of xr:uid).
        var templatePath = PathHelper.GetFile("xlsx/TestIssue1077.xlsx");
        using var filled = new MemoryStream();
        _templater.FillTemplate(filled, templatePath, new Dictionary<string, object?> { ["name"] = "Jack" });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(filled);
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 10);

        var root = XDocument.Parse(sheetXml).Root!;
        var autoFilter = Assert.Single(root.Elements(Main + "autoFilter"));
        Assert.Equal("F4:H4", autoFilter.Attribute("ref")!.Value);
        Assert.NotNull(autoFilter.Attribute(Revision + "uid"));
        Assert.Single(root.Elements(Main + "phoneticPr"));
    }

    [Fact]
    public void ConditionalFormatting_IsWrittenAsCompactMarkup()
    {
        // Breaks if: the conditionalFormatting elements, which are written after the rows, are serialized on their own and
        // declare the SpreadsheetML namespace again.
        using var template = NewTemplate(ws =>
        {
            ws.Cell("A1").Value = "{{name}}";
            ws.Cell("B1").Value = "{{answer}}";
            ws.Range("B1:B10").AddConditionalFormat().WhenEquals("\"Yes\"").Fill.SetBackgroundColor(XLColor.Red);
            ws.Range("C1:D2").AddConditionalFormat().WhenEquals("1").Fill.SetBackgroundColor(XLColor.Blue);
        });

        using var filled = Fill(template, new Dictionary<string, object?> { ["name"] = "Jack", ["answer"] = "Yes" });

        var sheetXml = SheetMarkupAssert.ReadSheetXml(filled);
        SheetMarkupAssert.AssertCompact(sheetXml, minimumCells: 2);

        var sqrefs = XDocument.Parse(sheetXml).Root!.Elements(Main + "conditionalFormatting")
            .Select(cf => cf.Attribute("sqref")!.Value)
            .Order();
        Assert.Equal(["B1:B10", "C1:D2"], sqrefs);
    }

    [Fact]
    public void ParametrizedSheets_AreWrittenAsCompactMarkup()
    {
        // Breaks if: the sheets that are generated from one template sheet for the items of a collection are not written
        // as compact markup, or the namespace scope of one sheet is not set for the next one.
        using var template = NewTemplate(ws =>
        {
            ws.Name = "$Items$";
            ws.Cell("A1").Value = "{{Name}}";
            ws.Cell("B1").Value = "{{Value}}";
        });

        using var path = AutoDeletingPath.Create();
        _templater.FillTemplate(path.ToString(), template, new
        {
            Items = new[]
            {
                new { Name = "A", Value = 1 },
                new { Name = "B", Value = 2 },
                new { Name = "C", Value = 3 },
            }
        });

        for (var sheet = 1; sheet <= 3; sheet++)
            SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(path.ToString(), $"xl/worksheets/sheet{sheet}.xml"), minimumCells: 2);

        var sheetNames = _importer.GetSheetNames(path.ToString()).ToList();
        Assert.Equal(3, sheetNames.Count);
        Assert.Equal(["A", "B", "C"], sheetNames.Select(name => (string)_importer.Query(path.ToString(), sheetName: name).First().A));
        Assert.Equal([1d, 2d, 3d], sheetNames.Select(name => Convert.ToDouble(_importer.Query(path.ToString(), sheetName: name).First().B)));
    }

    // ------------------------------------------------ MergeSameCells rewrites the sheets of an existing file

    [Fact]
    public void MergeSameCells_OnWorksheetWithDefaultNamespace_IsWrittenAsCompactMarkup()
    {
        // Breaks if: the sheets that are rewritten by MergeSameCells (they share the row rendering of the templates) are
        // not written as compact markup.
        using var merged = AutoDeletingPath.Create();
        _templater.MergeSameCells(merged.ToString(), PathHelper.GetFile("xlsx/TestMergeWithTag.xlsx"));

        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(merged.ToString()), minimumCells: 20);

        var mergedCells = SheetHelper.GetFirstSheetMergedCells(merged.ToString());
        Assert.Equal("A2:A4", mergedCells[0]);
        Assert.Equal("C3:C4", mergedCells[1]);
        Assert.Equal("A7:A8", mergedCells[2]);
    }

    [Fact]
    public void MergeSameCells_OnWorksheetWithPrefix_IsWrittenAsCompactMarkup()
    {
        // Breaks if: a sheet written by MiniExcel itself (its elements use the x: prefix) is rewritten with a declaration
        // on its cells or on the autoFilter, which is a child of the worksheet and so is written with the prefix.
        using var exported = AutoDeletingPath.Create();
        _exporter.Export(exported.ToString(), new[]
        {
            new { A = "1", B = "x" },
            new { A = "1", B = "y" },
            new { A = "2", B = "z" },
        });

        using var merged = AutoDeletingPath.Create();
        _templater.MergeSameCells(merged.ToString(), exported.ToString());

        // 2 headers + 3 rows of 2 cells
        SheetMarkupAssert.AssertCompact(SheetMarkupAssert.ReadSheetXml(merged.ToString()), minimumCells: 8);

        var rows = _importer.Query(merged.ToString()).ToList();
        Assert.Equal(4, rows.Count);
        Assert.Equal("1", rows[1].A);
        Assert.Equal("x", rows[1].B);
        Assert.Equal("2", rows[3].A);
        Assert.Equal("z", rows[3].B);
    }
}
