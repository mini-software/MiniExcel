using System.Xml.Linq;
using MiniExcelLib.Core.Enums;
using MiniExcelLib.OpenXml.Picture;
using MiniExcelLib.OpenXml.Tests.Utils;
using MiniExcelLib.Tests.Common.Utils;

namespace MiniExcelLib.OpenXml.Tests.Templates;

public class MiniExcelTemplateTests
{
    private readonly OpenXmlImporter _excelImporter = MiniExcelV2.Importers.GetOpenXmlImporter();
    private readonly OpenXmlTemplater _excelTemplater = MiniExcelV2.Templaters.GetOpenXmlTemplater();

    [Fact]
    public void TestImageType()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestImageType.xlsx");
        string absolutePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, templatePath));

        using var path = AutoDeletingPath.Create();
        File.Copy(absolutePath, path.FilePath, overwrite: true); // Copy the template file

        var img1Bytes = File.ReadAllBytes(PathHelper.GetFile("xlsx/Issue327/TestIssue327.png"));
        var img2Bytes = File.ReadAllBytes(PathHelper.GetFile("xlsx/Issue327/TestIssue327.png"));
        var img3Bytes = File.ReadAllBytes(PathHelper.GetFile("xlsx/Issue327/TestIssue327.png"));

        var pictures = new[]
        {
            new MiniExcelPicture
            {
                CellAddress = "B2",
                ImageBytes = img1Bytes,
                PictureType = "png",
                ImgType = XlsxImgType.AbsoluteAnchor,
                Location = new System.Drawing.Point(255,255),
                WidthPx = 1920,
                HeightPx = 1032
            },
            new MiniExcelPicture
            {
                CellAddress = "D4",
                ImageBytes = img2Bytes,
                PictureType = "png",
                ImgType = XlsxImgType.TwoCellAnchor,
                WidthPx = 28,
                HeightPx = 28
            },
            new MiniExcelPicture
            {
                CellAddress = "F6",
                ImageBytes = img3Bytes,
                PictureType = "png",
                ImgType = XlsxImgType.OneCellAnchor,
                WidthPx = 1920,
                HeightPx = 1032
            }
        };

        // Act
        _excelTemplater.AddPicture(path.ToString(), pictures);

        // Assert
        using var zip = ZipFile.OpenRead(path.FilePath);
        var mediaEntries = zip.Entries.Where(x => x.FullName.StartsWith("xl/media/")).ToList();
        Assert.Equal(pictures.Length, mediaEntries.Count);

        XNamespace spreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        XNamespace artNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace relationshipNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace packageNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        using var sheetStream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var drawingId = XDocument.Load(sheetStream).Descendants(spreadsheetNs + "drawing")
            .Single().Attribute(relationshipNs + "id")!.Value;
        using var sheetRelsStream = zip.GetEntry("xl/worksheets/_rels/sheet1.xml.rels")!.Open();
        var drawingRelationship = XDocument.Load(sheetRelsStream).Descendants(packageNs + "Relationship")
            .Single(r => (string?)r.Attribute("Id") == drawingId);
        Assert.EndsWith("/drawing", (string)drawingRelationship.Attribute("Type")!);

        var drawingUri = new Uri(new Uri("http://package/xl/worksheets/sheet1.xml"),
            (string)drawingRelationship.Attribute("Target")!);
        var drawingPath = drawingUri.AbsolutePath.TrimStart('/');
        using var drawingStream = zip.GetEntry(drawingPath)!.Open();
        var anchors = XDocument.Load(drawingStream).Root!.Elements()
            .Where(a => a.Element(drawingNs + "pic") is not null).ToList();

        // Inspect raw EMUs so that loading an image cannot round away a size regression.
        var picB2 = anchors.FirstOrDefault(a => a.Name == drawingNs + "absoluteAnchor");
        Assert.NotNull(picB2);
        Assert.Equal(1920L * 9525, (long)picB2.Element(drawingNs + "ext")!.Attribute("cx")!);
        Assert.Equal(1032L * 9525, (long)picB2.Element(drawingNs + "ext")!.Attribute("cy")!);

        Assert.Contains(anchors, a => a.Name == drawingNs + "twoCellAnchor"
            && (string?)a.Element(drawingNs + "from")?.Element(drawingNs + "col") == "3"
            && (string?)a.Element(drawingNs + "from")?.Element(drawingNs + "row") == "3"
            && ((string?)a.Attribute("editAs") is null or "twoCell"));
        Assert.Contains(anchors, a => a.Name == drawingNs + "oneCellAnchor"
            && (string?)a.Element(drawingNs + "from")?.Element(drawingNs + "col") == "5"
            && (string?)a.Element(drawingNs + "from")?.Element(drawingNs + "row") == "5");

        var drawingRelsPath = drawingPath.Insert(drawingPath.LastIndexOf('/') + 1, "_rels/") + ".rels";
        using var drawingRelsStream = zip.GetEntry(drawingRelsPath)!.Open();
        var imageRelationships = XDocument.Load(drawingRelsStream).Descendants(packageNs + "Relationship").ToList();
        foreach (var anchor in anchors)
        {
            var embedId = anchor.Descendants(artNs + "blip").Single().Attribute(relationshipNs + "embed")!.Value;
            var imageRelationship = imageRelationships.Single(r => (string?)r.Attribute("Id") == embedId);
            Assert.EndsWith("/image", (string)imageRelationship.Attribute("Type")!);
            var imageUri = new Uri(drawingUri, (string)imageRelationship.Attribute("Target")!);
            Assert.NotNull(zip.GetEntry(imageUri.AbsolutePath.TrimStart('/')));
        }
    }

    [Fact]
    public void DatatableTemptyRowTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplex.xlsx");
        {
            using var path = AutoDeletingPath.Create();

            var managers = new DataTable();
            managers.Columns.Add("name");
            managers.Columns.Add("department");

            var employees = new DataTable();
            employees.Columns.Add("name");
            employees.Columns.Add("department");

            var value = new Dictionary<string, object>
            {
                ["title"] = "FooCompany",
                ["managers"] = managers,
                ["employees"] = employees
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal(4, rows.Count);
            
            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:C5", dimension);
        }
        {
            using var path = AutoDeletingPath.Create();

            var managers = new DataTable();
            managers.Columns.Add("name");
            managers.Columns.Add("department");
            managers.Rows.Add("Jack", "HR");

            var employees = new DataTable();
            employees.Columns.Add("name");
            employees.Columns.Add("department");
            employees.Rows.Add("Wade", "HR");

            var value = new Dictionary<string, object>()
            {
                ["title"] = "FooCompany",
                ["managers"] = managers,
                ["employees"] = employees
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal(5, rows.Count);            

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:C5", dimension);
        }
    }

    [Fact]
    public void DatatableTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplex.xlsx");
        using var file = AutoDeletingPath.Create();
        var path = file.ToString();

        var managers = new DataTable();
        managers.Columns.Add("name");
        managers.Columns.Add("department");
        managers.Rows.Add("Jack", "HR");
        managers.Rows.Add("Loan", "IT");

        var employees = new DataTable();
        employees.Columns.Add("name");
        employees.Columns.Add("department");
        employees.Rows.Add("Wade", "HR");
        employees.Rows.Add("Felix", "HR");
        employees.Rows.Add("Eric", "IT");
        employees.Rows.Add("Keaton", "IT");

        var value = new Dictionary<string, object>()
        {
            ["title"] = "FooCompany",
            ["managers"] = managers,
            ["employees"] = employees
        };
        _excelTemplater.FillTemplate(path, templatePath, value);

        {
            var rows = _excelImporter.Query(path).ToList();

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);

            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);
        }

        {
            var rows = _excelImporter.Query(path, sheetName: "Sheet2").ToList();
            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);
        }
    }


    [Fact]
    public void DapperTemplateTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplex.xlsx");
        using var file = AutoDeletingPath.Create();
        var path = file.ToString();

        var connection = Db.GetConnection("Data Source=:memory:");
        var value = new Dictionary<string, object>
        {
            ["title"] = "FooCompany",
            ["managers"] = connection.Query("select 'Jack' name,'HR' department union all select 'Loan','IT'"),
            ["employees"] = connection.Query("select 'Wade' name,'HR' department union all select 'Felix','HR' union all select 'Eric','IT' union all select 'Keaton','IT'")
        };
        _excelTemplater.FillTemplate(path, templatePath, value);

        {
            var rows = _excelImporter.Query(path).ToList();
            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);
        }

        {
            var rows = _excelImporter.Query(path, sheetName: "Sheet2").ToList();
            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);
        }
    }


    [Fact]
    public void DictionaryTemplateTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplex.xlsx");
        using var file = AutoDeletingPath.Create();
        var path = file.ToString();

        var value = new Dictionary<string, object>
        {
            ["title"] = "FooCompany",
            ["managers"] = new[]
            {
                new Dictionary<string, object> { ["name"] = "Jack", ["department"] = "HR" },
                new Dictionary<string, object> { ["name"] = "Loan", ["department"] = "IT" }
            },
            ["employees"] = new[]
            {
                new Dictionary<string, object> { ["name"] = "Wade", ["department"] = "HR" },
                new Dictionary<string, object> { ["name"] = "Felix", ["department"] = "HR" },
                new Dictionary<string, object> { ["name"] = "Eric", ["department"] = "IT" },
                new Dictionary<string, object> { ["name"] = "Keaton", ["department"] = "IT" }
            }
        };
        _excelTemplater.FillTemplate(path, templatePath, value);

        {
            var rows = _excelImporter.Query(path).ToList();
            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);
        }

        {
            var rows = _excelImporter.Query(path, sheetName: "Sheet2").ToList();
            Assert.Equal(9, rows.Count);

            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
            Assert.Equal("A1:C9", dimension);
        }
    }

    [Fact]
    public void GroupTemplateTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFillGroup.xlsx");
        var file = AutoDeletingPath.Create();
        var path = file.ToString();

        var value = new
        {
            employees = new List<Employee>
            {
                new() { name = "Jack", department = "HR" },
                new() { name = "Jack", department = "IT" },
                new() { name = "Loan", department = "IT" },
                new() { name = "Eric", department = "IT" },
                new() { name = "Eric", department = "HR" },
                new() { name = "Keaton", department = "IT" },
                new() { name = "Felix", department = "HR" }
            }
        };
        _excelTemplater.FillTemplate(path, templatePath, value);

        var rows = _excelImporter.Query(path).ToList();
        Assert.Equal(16, rows.Count);

        Assert.Equal("Jack", rows[1].A);
        Assert.Equal("Jack", rows[2].A);
        Assert.Equal("HR", rows[2].B);
        Assert.Equal("Jack", rows[3].A);
        Assert.Equal("IT", rows[3].B);

        Assert.Equal("Loan", rows[4].A);
        Assert.Equal("Loan", rows[5].A);
        Assert.Equal("IT", rows[5].B);

        Assert.Equal("Eric", rows[6].A);
        Assert.Equal("Eric", rows[7].A);
        Assert.Equal("IT", rows[7].B);
        Assert.Equal("Eric", rows[8].A);
        Assert.Equal("HR", rows[8].B);

        Assert.Equal("Keaton", rows[9].A);
        Assert.Equal("Keaton", rows[10].A);
        Assert.Equal("IT", rows[10].B);

        Assert.Equal("Felix", rows[11].A);
        Assert.Equal("Felix", rows[12].A);
        Assert.Equal("HR", rows[12].B);

        var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path);
        Assert.Equal("A1:B20", dimension);
    }

    [Fact]
    public void IfStatementComparesNumbersIndependentlyOfCurrentCulture()
    {
        using var templatePath = AutoDeletingPath.Create();
        var templateRows = new[]
        {
            new Dictionary<string, object> { ["Name"] = "{{items.name}}", ["Grade"] = "@if(score == 3.5)\nhigh\n@else\nlow\n@endif" }
        };
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(templatePath.ToString(), templateRows);

        using var path = AutoDeletingPath.Create();
        var currentCulture = CultureInfo.CurrentCulture;
        try
        {
            // In de-DE "." is the group separator, so the literal 3.5 also reads as 35
            CultureInfo.CurrentCulture = new CultureInfo("de-DE");
            var value = new
            {
                items = new[] { new { name = "Jack", score = 3.5 } }
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath.ToString(), value);
        }
        finally
        {
            CultureInfo.CurrentCulture = currentCulture;
        }

        var rows = _excelImporter.Query(path.ToString()).ToList();
        string grade = rows[1].B;
        Assert.Equal("high", grade.Trim());
    }

    [Fact]
    public void TestGithubProject()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateGithubProjects.xlsx");
        var path = AutoDeletingPath.Create();

        var projects = new[]
        {
            new
            {
                Name = "MiniExcel",
                Link = "https://github.com/mini-software/MiniExcel",
                Star = 146,
                CreateTime = new DateTime(2021, 03, 01)
            },
            new
            {
                Name = "HtmlTableHelper",
                Link = "https://github.com/mini-software/HtmlTableHelper",
                Star = 16,
                CreateTime = new DateTime(2020, 02, 01)
            },
            new
            {
                Name = "PocoClassGenerator",
                Link = "https://github.com/mini-software/PocoClassGenerator",
                Star = 16,
                CreateTime = new DateTime(2019, 03, 17)
            }
        };
        var value = new
        {
            User = "ITWeiHan",
            Projects = projects,
            TotalStar = projects.Sum(s => s.Star)
        };
        _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

        var rows = _excelImporter.Query(path.ToString()).ToList();
        Assert.Equal("ITWeiHan Github Projects", rows[0].B);
        Assert.Equal("Total Star : 178", rows[8].C);

        var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
        Assert.Equal("A1:D9", dimension);
    }

    [Theory]
    [InlineData("@if(score > 3)", "high")]
    [InlineData("@if(score < 3)", "low")]
    [InlineData("@if(score >= 4)", "high")]
    [InlineData("@if(score <= 3)", "low")]
    public void IfStatementSupportsGreaterAndLessThanOperators(string condition, string expected)
    {
        // The cell XML stores ">" and "<" as "&gt;" and "&lt;"
        using var templatePath = AutoDeletingPath.Create();
        var templateRows = new[]
        {
            new Dictionary<string, object> { ["Name"] = "{{items.name}}", ["Grade"] = $"{condition}\nhigh\n@else\nlow\n@endif" }
        };
        MiniExcelV2.Exporters.GetOpenXmlExporter().Export(templatePath.ToString(), templateRows);

        using var path = AutoDeletingPath.Create();
        _excelTemplater.FillTemplate(path.ToString(), templatePath.ToString(), new { items = new[] { new { name = "Jack", score = 4 } } });

        var rows = _excelImporter.Query(path.ToString()).ToList();
        string grade = rows[1].B;
        Assert.Equal(expected, grade.Trim());
    }

    [Fact]
    public void TestIEnumerableType()
    {
        {
            var templatePath = PathHelper.GetFile("xlsx/TestIEnumerableType.xlsx");
            using var path = AutoDeletingPath.Create();

            //1. By POCO
            var poco = new TestIEnumerableTypePoco
            {
                @string = "string",
                @int = 123,
                @decimal = 123.45m,
                @double = 123.33,
                datetime = new DateTime(2021, 4, 1),
                @bool = true,
                Guid = Guid.NewGuid()
            };

            var value = new
            {
                Ts = new[]
                {
                    poco,
                    new TestIEnumerableTypePoco(),
                    null,
                    new TestIEnumerableTypePoco(),
                    poco
                }
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query<TestIEnumerableTypePoco>(path.ToString()).ToList();
            Assert.Equal(poco.@string, rows[0].@string);
            Assert.Equal(poco.@int, rows[0].@int);
            Assert.Equal(poco.@double, rows[0].@double);
            Assert.Equal(poco.@decimal, rows[0].@decimal);
            Assert.Equal(poco.@bool, rows[0].@bool);
            Assert.Equal(poco.datetime, rows[0].datetime);
            Assert.Equal(poco.Guid, rows[0].Guid);

            Assert.Null(rows[1].@string);
            Assert.Null(rows[1].@int);
            Assert.Null(rows[1].@double);
            Assert.Null(rows[1].@decimal);
            Assert.Null(rows[1].@bool);
            Assert.Null(rows[1].datetime);
            Assert.Null(rows[1].Guid);

            // special input null but query is empty vo
            Assert.Null(rows[2].@string);
            Assert.Null(rows[2].@int);
            Assert.Null(rows[2].@double);
            Assert.Null(rows[2].@decimal);
            Assert.Null(rows[2].@bool);
            Assert.Null(rows[2].datetime);
            Assert.Null(rows[2].Guid);

            Assert.Null(rows[3].@string);
            Assert.Null(rows[3].@int);
            Assert.Null(rows[3].@double);
            Assert.Null(rows[3].@decimal);
            Assert.Null(rows[3].@bool);
            Assert.Null(rows[3].datetime);
            Assert.Null(rows[3].Guid);


            Assert.Equal(poco.@string, rows[4].@string);
            Assert.Equal(poco.@int, rows[4].@int);
            Assert.Equal(poco.@double, rows[4].@double);
            Assert.Equal(poco.@decimal, rows[4].@decimal);
            Assert.Equal(poco.@bool, rows[4].@bool);
            Assert.Equal(poco.datetime, rows[4].datetime);
            Assert.Equal(poco.Guid, rows[4].Guid);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:G6", dimension);
        }
    }

    [Fact]
    public void TestTemplateTypeMapping()
    {
        {
            var templatePath = PathHelper.GetFile("xlsx/TestITemplateTypeAutoMapping.xlsx");
            using var path = AutoDeletingPath.Create();

            //1. By POCO
            var value = new TestIEnumerableTypePoco
            {
                @string = "string",
                @int = 123,
                @decimal = 123.45m,
                @double = 123.33,
                datetime = new DateTime(2021, 4, 1),
                @bool = true,
                Guid = Guid.NewGuid()
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query<TestIEnumerableTypePoco>(path.ToString()).ToList();
            Assert.Equal(value.@string, rows[0].@string);
            Assert.Equal(value.@int, rows[0].@int);
            Assert.Equal(value.@double, rows[0].@double);
            Assert.Equal(value.@decimal, rows[0].@decimal);
            Assert.Equal(value.@bool, rows[0].@bool);
            Assert.Equal(value.datetime, rows[0].datetime);
            Assert.Equal(value.Guid, rows[0].Guid);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:G2", dimension);
        }
    }

    [Fact]
    public void TemplateCenterEmptyTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateCenterEmpty.xlsx");
        using var path = AutoDeletingPath.Create();
        var value = new
        {
            Tests = Enumerable.Range(1, 5).Select(i => new { test1 = i, test2 = i })
        };
        _excelTemplater.FillTemplate(path.ToString(), templatePath, value);
    }

    [Fact]
    public void TemplateValuesDoNotDependOnCurrentCulture()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateEasyFill.xlsx");
        using var path = AutoDeletingPath.Create();

        var currentCulture = CultureInfo.CurrentCulture;
        try
        {
            // In de-DE "." is the group separator, so "01.01.2021" also reads as the number 1012021
            CultureInfo.CurrentCulture = new CultureInfo("de-DE");
            var value = new
            {
                Name = "Jack",
                CreateDate = new DateOnly(2021, 01, 01),
                VIP = true,
                Points = 1.5
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);
        }
        finally
        {
            CultureInfo.CurrentCulture = currentCulture;
        }

        var rows = _excelImporter.Query(path.ToString()).ToList();
        object createDate = rows[1].B;
        object points = rows[1].D;
        Assert.Equal("01.01.2021", createDate);
        Assert.Equal(1.5, points);

        // A value in exponent notation that underflows decimal is not written as 0
        using var tinyPath = AutoDeletingPath.Create();

        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("sv-SE");
            _excelTemplater.FillTemplate(tinyPath.ToString(), templatePath, new { Name = "Jack", CreateDate = new DateOnly(2021, 01, 01), VIP = true, Points = 1e-30 });
        }
        finally
        {
            CultureInfo.CurrentCulture = currentCulture;
        }

        object tinyPoints = _excelImporter.Query(tinyPath.ToString()).ToList()[1].D;
        Assert.NotEqual(0d, Convert.ToDouble(tinyPoints, CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData("th-TH")]
    [InlineData("fi-FI")]
    // th-TH formats dates with the Buddhist calendar (2021 is 2564) and fi-FI separates hours with "."
    public void TemplateDatesIgnoreCurrentCulture(string cultureName)
    {
        var culture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo(cultureName);

            using var scalarPath = AutoDeletingPath.Create();
            _excelTemplater.FillTemplate(scalarPath.ToString(), PathHelper.GetFile("xlsx/TestTemplateEasyFill.xlsx"), new
            {
                Name = "Jack",
                CreateDate = new DateTime(2021, 01, 01, 13, 45, 0),
                VIP = true,
                Points = 123
            });
            var scalarRows = _excelImporter.Query(scalarPath.ToString()).ToList();
            Assert.Equal("2021-01-01 13:45:00", scalarRows[1].B);

            // A date inside other text skips the DateTime branch of the scalar path
            using var mixedTemplatePath = AutoDeletingPath.Create();
            MiniExcelV2.Exporters.GetOpenXmlExporter().Export(mixedTemplatePath.ToString(), new[]
            {
                new Dictionary<string, object> { ["Label"] = "Created: {{CreateDate}}" }
            });

            using var mixedPath = AutoDeletingPath.Create();
            _excelTemplater.FillTemplate(mixedPath.ToString(), mixedTemplatePath.ToString(), new { CreateDate = new DateTime(2021, 01, 01, 13, 45, 0) });
            var mixedRows = _excelImporter.Query(mixedPath.ToString()).ToList();
            Assert.Equal("Created: 2021-01-01 13:45:00", mixedRows[1].A);

            using var listPath = AutoDeletingPath.Create();
            _excelTemplater.FillTemplate(listPath.ToString(), PathHelper.GetFile("xlsx/TestTemplateGithubProjects.xlsx"), new
            {
                User = "ITWeiHan",
                Projects = new[] { new { Name = "MiniExcel", Link = "https://github.com/mini-software/MiniExcel", Star = 146, CreateTime = new DateTime(2021, 03, 01, 13, 45, 0) } },
                TotalStar = 146
            });
            var listRows = _excelImporter.Query(listPath.ToString()).ToList();
            Assert.Contains(listRows, row => ((IDictionary<string, object>)row).Values.Contains("2021-03-01 13:45:00"));
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }
    }

    [Fact]
    public void TemplateBasicTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateEasyFill.xlsx");
        {
            using var path = AutoDeletingPath.Create();

            // 1. By POCO
            var value = new
            {
                Name = "Jack",
                CreateDate = new DateTime(2021, 01, 01),
                VIP = true,
                Points = 123
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal("Jack", rows[1].A);
            Assert.Equal("2021-01-01 00:00:00", rows[1].B);
            Assert.Equal(true, rows[1].C);
            Assert.Equal(123, rows[1].D);
            Assert.Equal("Jack has 123 points", rows[1].E);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:E2", dimension);
        }

        {
            using var path = AutoDeletingPath.Create();
            var templateBytes = File.ReadAllBytes(templatePath);
            // 1. By POCO
            var value = new
            {
                Name = "Jack",
                CreateDate = new DateTime(2021, 01, 01),
                VIP = true,
                Points = 123
            };
            _excelTemplater.FillTemplate(path.ToString(), templateBytes, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal("Jack", rows[1].A);
            Assert.Equal("2021-01-01 00:00:00", rows[1].B);
            Assert.Equal(true, rows[1].C);
            Assert.Equal(123, rows[1].D);
            Assert.Equal("Jack has 123 points", rows[1].E);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:E2", dimension);
        }

        {
            var path = AutoDeletingPath.Create();
            var templateBytes = File.ReadAllBytes(templatePath);

            // 1. By POCO
            var value = new
            {
                Name = "Jack",
                CreateDate = new DateTime(2021, 01, 01),
                VIP = true,
                Points = 123
            };
            using (var stream = File.Create(path.ToString()))
            {
                _excelTemplater.FillTemplate(stream, templateBytes, value);
            }

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal("Jack", rows[1].A);
            Assert.Equal("2021-01-01 00:00:00", rows[1].B);
            Assert.Equal(true, rows[1].C);
            Assert.Equal(123, rows[1].D);
            Assert.Equal("Jack has 123 points", rows[1].E);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:E2", dimension);
        }

        {
            using var path = AutoDeletingPath.Create();

            // 2. By Dictionary
            var value = new Dictionary<string, object>
            {
                ["Name"] = "Jack",
                ["CreateDate"] = new DateTime(2021, 01, 01),
                ["VIP"] = true,
                ["Points"] = 123
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal("Jack", rows[1].A);
            Assert.Equal("2021-01-01 00:00:00", rows[1].B);
            Assert.Equal(true, rows[1].C);
            Assert.Equal(123, rows[1].D);
            Assert.Equal("Jack has 123 points", rows[1].E);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:E2", dimension);
        }
    }

    [Fact]
    public void TestIEnumerable()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEmumerableFill.xlsx");
        {
            using var path = AutoDeletingPath.Create();

            //1. By POCO
            var value = new
            {
                employees = new[]
                {
                    new { name = "Jack", department = "HR" },
                    new { name = "Lisa", department = "HR" },
                    new { name = "John", department = "HR" },
                    new { name = "Mike", department = "IT" },
                    new { name = "Neo", department = "IT" },
                    new { name = "Loan", department = "IT" }
                }
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:B7", dimension);
        }

        {
            using var path = AutoDeletingPath.Create();

            //2. By Dictionary
            var value = new Dictionary<string, object>
            {
                ["employees"] = new[]
                {
                    new { name = "Jack", department = "HR" },
                    new { name = "Lisa", department = "HR" },
                    new { name = "John", department = "HR" },
                    new { name = "Mike", department = "IT" },
                    new { name = "Neo", department = "IT" },
                    new { name = "Loan", department = "IT" }
                }
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:B7", dimension);
        }

        {
            using var path = AutoDeletingPath.Create();

            //3. By DataTable
            var dt = new DataTable();
            {
                dt.Columns.Add("name");
                dt.Columns.Add("department");
                dt.Rows.Add("Jack", "HR");
                dt.Rows.Add("Lisa", "HR");
                dt.Rows.Add("John", "HR");
                dt.Rows.Add("Mike", "IT");
                dt.Rows.Add("Neo", "IT");
                dt.Rows.Add("Loan", "IT");
            }
            var value = new Dictionary<string, object>
            {
                ["employees"] = dt
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:B7", dimension);
        }
    }

    [Fact]
    public void TestIEnumerableWithFormulas()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateBasicIEnumerableFillWithFormulas.xlsx");
        using var path = AutoDeletingPath.Create();

        var value = new
        {
            employees = new[]
            {
                new { name = "Jack", department = "HR", salary = 90000 },
                new { name = "Lisa", department = "HR", salary = 150000 },
                new { name = "John", department = "HR", salary = 64000 },
                new { name = "Mike", department = "IT", salary = 87000 },
                new { name = "Neo", department = "IT", salary = 98000 },
                new { name = "Joan", department = "IT", salary = 120000 }
            }
        };
        _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

        var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
        Assert.Equal("A1:C13", dimension);
    }

    [Fact]
    public void TemplateTest()
    {
        var templatePath = PathHelper.GetFile("xlsx/TestTemplateComplex.xlsx");
        {
            using var path = AutoDeletingPath.Create();
            using var templateStream = File.OpenRead(templatePath);

            // 1. By Class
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
            _excelTemplater.FillTemplate(path.ToString(), templateStream, value);

            {
                var rows = _excelImporter.Query(path.ToString()).ToList();

                Assert.Equal(9, rows.Count);

                Assert.Equal("FooCompany", rows[0].A);
                Assert.Equal("Jack", rows[2].B);
                Assert.Equal("HR", rows[2].C);
                Assert.Equal("Loan", rows[3].B);
                Assert.Equal("IT", rows[3].C);

                Assert.Equal("Wade", rows[5].B);
                Assert.Equal("HR", rows[5].C);
                Assert.Equal("Felix", rows[6].B);
                Assert.Equal("HR", rows[6].C);

                Assert.Equal("Eric", rows[7].B);
                Assert.Equal("IT", rows[7].C);
                Assert.Equal("Keaton", rows[8].B);
                Assert.Equal("IT", rows[8].C);

                var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
                Assert.Equal("A1:C9", dimension);
            }

            {
                var rows = _excelImporter.Query(path.ToString(), sheetName: "Sheet2").ToList();

                Assert.Equal(9, rows.Count);

                Assert.Equal("FooCompany", rows[0].A);
                Assert.Equal("Jack", rows[2].B);
                Assert.Equal("HR", rows[2].C);
                Assert.Equal("Loan", rows[3].B);
                Assert.Equal("IT", rows[3].C);

                Assert.Equal("Wade", rows[5].B);
                Assert.Equal("HR", rows[5].C);
                Assert.Equal("Felix", rows[6].B);
                Assert.Equal("HR", rows[6].C);

                Assert.Equal("Eric", rows[7].B);
                Assert.Equal("IT", rows[7].C);
                Assert.Equal("Keaton", rows[8].B);
                Assert.Equal("IT", rows[8].C);

                var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
                Assert.Equal("A1:C9", dimension);
            }
        }


        {
            using var path = AutoDeletingPath.Create();

            // 2. By Dictionary
            var value = new Dictionary<string, object>()
            {
                ["title"] = "FooCompany",
                ["managers"] = new[]
                {
                    new { name = "Jack", department = "HR" },
                    new { name = "Loan", department = "IT" }
                },
                ["employees"] = new[]
                {
                    new { name = "Wade", department = "HR" },
                    new { name = "Felix", department = "HR" },
                    new { name = "Eric", department = "IT" },
                    new { name = "Keaton", department = "IT" }
                }
            };
            _excelTemplater.FillTemplate(path.ToString(), templatePath, value);

            var rows = _excelImporter.Query(path.ToString()).ToList();
            Assert.Equal("FooCompany", rows[0].A);
            Assert.Equal("Jack", rows[2].B);
            Assert.Equal("HR", rows[2].C);
            Assert.Equal("Loan", rows[3].B);
            Assert.Equal("IT", rows[3].C);

            Assert.Equal("Wade", rows[5].B);
            Assert.Equal("HR", rows[5].C);
            Assert.Equal("Felix", rows[6].B);
            Assert.Equal("HR", rows[6].C);

            Assert.Equal("Eric", rows[7].B);
            Assert.Equal("IT", rows[7].C);
            Assert.Equal("Keaton", rows[8].B);
            Assert.Equal("IT", rows[8].C);

            var dimension = SheetHelper.GetFirstSheetDimensionRefValue(path.ToString());
            Assert.Equal("A1:C9", dimension);
        }
    }

    [Fact]
    public void TestMergeSameCellsWithTag()
    {
        var path = PathHelper.GetFile("xlsx/TestMergeWithTag.xlsx");
        using var mergedFilePath = AutoDeletingPath.Create();

        _excelTemplater.MergeSameCells(mergedFilePath.ToString(), path);
        var mergedCells = SheetHelper.GetFirstSheetMergedCells(mergedFilePath.ToString());

        Assert.Equal("A2:A4", mergedCells[0]);
        Assert.Equal("C3:C4", mergedCells[1]);
        Assert.Equal("A7:A8", mergedCells[2]);
    }

    [Fact]
    public void TestMergeSameCellsWithLimitTag()
    {
        var path = PathHelper.GetFile("xlsx/TestMergeWithLimitTag.xlsx");
        using var mergedFilePath = AutoDeletingPath.Create();
        using var stream = new FileStream(mergedFilePath.FilePath, FileMode.OpenOrCreate, FileAccess.ReadWrite);

        _excelTemplater.MergeSameCells(stream, path);
        var mergedCells = SheetHelper.GetFirstSheetMergedCells(mergedFilePath.ToString());

        Assert.Equal("A3:A4", mergedCells[0]);
        Assert.Equal("C3:C6", mergedCells[1]);
        Assert.Equal("A5:A6", mergedCells[2]);
    }

    static object GenerateRandomData()
    {
        List<Fund> fundList =
        [
            new()
            {
                Id = 1,
                Name = "E Fund Money A",
                Identity = new Identity(1, "FUND_000001"),
                SetupDate = new DateOnly(2019, 5, 20),
                NetValues = NetValue.GenerateRandomValues(1, new DateOnly(2025, 1, 1))
            },

            new()
            {
                Id = 2,
                Name = "Southern Growth Mixed",
                Identity = new Identity(2, "FUND_000002"),
                SetupDate = new DateOnly(2020, 3, 10),
                NetValues = NetValue.GenerateRandomValues(2, new DateOnly(2025, 1, 1))
            },

            new()
            {
                Id = 3,
                Name = "China Merchants Bond Fund",
                Identity = new Identity(3, "FUND_000003"),
                SetupDate = new DateOnly(2021, 7, 1),
                NetValues = NetValue.GenerateRandomValues(3, new DateOnly(2025, 1, 1))
            },

            new()
            {
                Id = 4,
                Name = "ChinaAMC CSI 300 ETF",
                Identity = new Identity(4, "FUND_000004"),
                SetupDate = new DateOnly(2018, 11, 5),
                NetValues = NetValue.GenerateRandomValues(4, new DateOnly(2025, 1, 1))
            },

            new()
            {
                Id = 5,
                Name = "ICBC Credit Suisse New Energy",
                Identity = new Identity(5, "FUND_000005"),
                SetupDate = new DateOnly(2022, 1, 25),
                NetValues = NetValue.GenerateRandomValues(5, new DateOnly(2025, 1, 1))
            }
        ];

        return new
        {
            Funds = fundList.Select(x => new
            {
                x.Id,
                x.Name,
                x.Identity,
                x.SetupDate,
                x.NetValues,
                Latest = new { Date = new DateOnly(2026,1,1), NetValue = 1 },
                SheetName = x.Name
            })
        };
    }

    [Fact]
    public async Task TestParametrizedSheet()
    {
        var value = GenerateRandomData();

        var templatePath = PathHelper.GetFile("xlsx/TestParametrizedSheet.xlsx");
        using var path = AutoDeletingPath.Create();
        await _excelTemplater.FillTemplateAsync(path.ToString(), templatePath, value, true);

        // Inspect the original XML: generated sheet parts currently lack the content-type
        // overrides required by the SDK, independently of the sheet expansion tested here.
        using var zip = ZipFile.OpenRead(path.ToString());
        XNamespace spreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace relationshipNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace packageNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        await using var workbookStream = zip.GetEntry("xl/workbook.xml")!.Open();
        await using var relationshipsStream = zip.GetEntry("xl/_rels/workbook.xml.rels")!.Open();
        var workbook = XDocument.Load(workbookStream);
        var relationships = XDocument.Load(relationshipsStream);
        var sheets = workbook.Descendants(spreadsheetNs + "sheet").Select(sheet =>
        {
            var id = (string)sheet.Attribute(relationshipNs + "id")!;
            var relationship = relationships.Descendants(packageNs + "Relationship")
                .Single(r => (string?)r.Attribute("Id") == id);
            Assert.EndsWith("/worksheet", (string)relationship.Attribute("Type")!);
            var sheetUri = new Uri(new Uri("http://package/xl/workbook.xml"),
                (string)relationship.Attribute("Target")!);
            using var sheetStream = zip.GetEntry(sheetUri.AbsolutePath.TrimStart('/'))!.Open();
            return (Name: (string)sheet.Attribute("name")!, Xml: XDocument.Load(sheetStream));
        }).ToList();

        var sharedStrings = new List<string>();
        if (zip.GetEntry("xl/sharedStrings.xml") is { } sharedStringsEntry)
        {
            await using var sharedStringsStream = sharedStringsEntry.Open();
            var doc = await XDocument.LoadAsync(sharedStringsStream, LoadOptions.None, CancellationToken.None);
            sharedStrings = doc
                .Descendants(spreadsheetNs + "si")
                .Select(si => string.Concat(si.Descendants(spreadsheetNs + "t").Select(t => t.Value)))
                .ToList();
        }

        string CellText(XDocument sheet, string address)
        {
            var cell = sheet.Descendants(spreadsheetNs + "c")
                .Single(c => (string?)c.Attribute("r") == address);
            var text = cell.Element(spreadsheetNs + "v")?.Value ?? "";
            return (string?)cell.Attribute("t") switch
            {
                "s" => sharedStrings[int.Parse(text, CultureInfo.InvariantCulture)],
                "inlineStr" => string.Concat(cell.Descendants(spreadsheetNs + "t").Select(t => t.Value)),
                _ => text
            };
        }
        
        Assert.Equal(7, sheets.Count);

        Assert.Equal("Sheet1", sheets[0].Name);
        Assert.Equal("1", CellText(sheets[0].Xml, "A1"));
        Assert.Equal("5", CellText(sheets[0].Xml, "A5"));
        Assert.Equal("E Fund Money A", CellText(sheets[0].Xml, "B1"));
        Assert.Equal("ICBC Credit Suisse New Energy", CellText(sheets[0].Xml, "B5"));
        Assert.Equal("FUND_000001", CellText(sheets[0].Xml, "C1"));
        Assert.Equal("FUND_000005", CellText(sheets[0].Xml, "C5"));
        Assert.Equal("2019", CellText(sheets[0].Xml, "E1"));
        Assert.Equal("2022", CellText(sheets[0].Xml, "E5"));
        
        Assert.Equal("Southern Growth Mixed", sheets[2].Name);
        Assert.Equal("2", CellText(sheets[2].Xml, "A1"));
        Assert.Equal("Southern Growth Mixed", CellText(sheets[2].Xml, "B1"));
        Assert.Equal(new DateOnly(2020, 3, 10).ToString(CultureInfo.CurrentCulture), CellText(sheets[2].Xml, "C1"));
        Assert.Equal(new DateOnly(2025, 1, 1).ToString(CultureInfo.CurrentCulture), CellText(sheets[2].Xml, "A3"));

        Assert.Equal("Sheet3", sheets[^1].Name);
        Assert.Equal("E Fund Money A", CellText(sheets[^1].Xml, "A1"));
        Assert.Equal("ICBC Credit Suisse New Energy", CellText(sheets[^1].Xml, "A5"));
        Assert.Equal(new DateOnly(2026, 1, 1).ToString(CultureInfo.CurrentCulture), CellText(sheets[^1].Xml, "B1"));
        Assert.Equal(new DateOnly(2026, 1, 1).ToString(CultureInfo.CurrentCulture), CellText(sheets[^1].Xml, "B5"));
        Assert.Equal("1", CellText(sheets[^1].Xml, "C1"));
        Assert.Equal("1", CellText(sheets[^1].Xml, "C5"));
    }

    private const string WorksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    /// <summary>
    /// The worksheet parts that the sheets of workbook.xml point to, and the parts that [Content_Types].xml declares as worksheets.
    /// Strict readers (OpenXML SDK, ClosedXML) need these two to be the same set.
    /// </summary>
    private static (List<string> Referenced, List<string> Declared) GetWorksheetParts(string path)
    {
        XNamespace spreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace relationshipNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace packageNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace typesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

        using var zip = ZipFile.OpenRead(path);
        using var workbookStream = zip.GetEntry("xl/workbook.xml")!.Open();
        using var relsStream = zip.GetEntry("xl/_rels/workbook.xml.rels")!.Open();
        using var typesStream = zip.GetEntry("[Content_Types].xml")!.Open();

        var targets = XDocument.Load(relsStream).Descendants(packageNs + "Relationship")
            .ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!);

        var referenced = XDocument.Load(workbookStream).Descendants(spreadsheetNs + "sheet")
            .Select(sheet => targets[(string)sheet.Attribute(relationshipNs + "id")!])
            .Select(target => target.StartsWith('/') ? target : "/xl/" + target)
            .Order().ToList();

        var declared = XDocument.Load(typesStream).Descendants(typesNs + "Override")
            .Where(o => (string?)o.Attribute("ContentType") == WorksheetContentType)
            .Select(o => (string)o.Attribute("PartName")!)
            .Order().ToList();

        return (referenced, declared);
    }

    [Fact]
    public void ParametrizedSheetsDeclareTheWorksheetContentTypeOfEveryGeneratedSheet()
    {
        using var template = AutoDeletingPath.Create();
        using (var wb = new ClosedXML.Excel.XLWorkbook())
        {
            wb.AddWorksheet("$Items$").Cell("A1").Value = "{{Name}}";
            wb.SaveAs(template.FilePath);
        }

        using var path = AutoDeletingPath.Create();
        _excelTemplater.FillTemplate(path.ToString(), template.FilePath, new { Items = new[] { new { Name = "A" }, new { Name = "B" }, new { Name = "C" } } });

        var (referenced, declared) = GetWorksheetParts(path.ToString());
        Assert.Equal(["/xl/worksheets/sheet1.xml", "/xl/worksheets/sheet2.xml", "/xl/worksheets/sheet3.xml"], referenced);
        Assert.Equal(referenced, declared);

        // ClosedXML reads through the OpenXML SDK, which rejects a worksheet part with a wrong content type
        using var reopened = new ClosedXML.Excel.XLWorkbook(path.ToString());
        Assert.Equal(["A", "B", "C"], reopened.Worksheets.Select(ws => ws.Cell("A1").GetString()));
    }

    [Fact]
    public void ParametrizedSheetsBetweenFixedSheetsDeclareTheWorksheetContentType()
    {
        using var template = AutoDeletingPath.Create();
        using (var wb = new ClosedXML.Excel.XLWorkbook())
        {
            wb.AddWorksheet("Summary").Cell("A1").Value = "{{Title}}";
            wb.AddWorksheet("$Items$").Cell("A1").Value = "{{Name}}";
            wb.AddWorksheet("Footer").Cell("A1").Value = "{{Title}}";
            wb.SaveAs(template.FilePath);
        }

        using var path = AutoDeletingPath.Create();
        _excelTemplater.FillTemplate(path.ToString(), template.FilePath, new { Title = "T", Items = new[] { new { Name = "A" }, new { Name = "B" } } });

        // 3 worksheets in the template, 4 in the result: the template alone cannot say which parts exist
        var (referenced, declared) = GetWorksheetParts(path.ToString());
        Assert.Equal(4, referenced.Count);
        Assert.Equal(referenced, declared);

        using var reopened = new ClosedXML.Excel.XLWorkbook(path.ToString());
        Assert.Equal(["T", "A", "B", "T"], reopened.Worksheets.Select(ws => ws.Cell("A1").GetString()));
    }

    [Fact]
    public void ParametrizedSheetsWithNoItemsDoNotLeaveWorksheetContentTypesBehind()
    {
        using var template = AutoDeletingPath.Create();
        using (var wb = new ClosedXML.Excel.XLWorkbook())
        {
            wb.AddWorksheet("$Items$").Cell("A1").Value = "{{Name}}";
            wb.AddWorksheet("$Others$").Cell("A1").Value = "{{Name}}";
            wb.AddWorksheet("Footer").Cell("A1").Value = "{{Title}}";
            wb.SaveAs(template.FilePath);
        }

        using var path = AutoDeletingPath.Create();
        _excelTemplater.FillTemplate(path.ToString(), template.FilePath, new { Title = "T", Items = Array.Empty<object>(), Others = Array.Empty<object>() });

        // 3 worksheets in the template, 1 in the result: no override may point at the two adjacent parts that are gone
        var (referenced, declared) = GetWorksheetParts(path.ToString());
        Assert.Equal(["/xl/worksheets/sheet1.xml"], referenced);
        Assert.Equal(referenced, declared);
    }
}
