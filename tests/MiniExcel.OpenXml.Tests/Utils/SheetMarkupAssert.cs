using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace MiniExcelLib.OpenXml.Tests.Utils;

/// <summary>
/// Checks the markup of a worksheet part written by the template engine. A worksheet declares its namespaces once, on its
/// root, and the rows below it are written as compact markup: a declaration repeated on a row or a cell, or the indentation
/// of the cells, only makes the part bigger (https://github.com/mini-software/MiniExcel/issues/1088). A declaration that binds
/// another prefix to a namespace the root declares already, or the same prefix to another namespace, is not a repeat.
/// </summary>
internal static class SheetMarkupAssert
{
    private const string MainUri = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Main = MainUri;

    // xmlns="..." as well as xmlns:prefix="..."
    private static readonly Regex Declaration = new(@"\sxmlns(?::(?<prefix>[A-Za-z_][\w.-]*))?=""(?<uri>[^""]*)""");

    private static readonly Regex CellStartTag = new(@"<(?:[A-Za-z_][\w.-]*:)?c[\s/>]");

    private static readonly Regex SheetData = new(
        @"<(?:[A-Za-z_][\w.-]*:)?sheetData[\s>].*?</(?:[A-Za-z_][\w.-]*:)?sheetData>", RegexOptions.Singleline);

    private static readonly Regex LineBreakBetweenTags = new(@">[ \t]*[\r\n]+[ \t]*<");

    public static string ReadSheetXml(string xlsxPath, string entryName = "xl/worksheets/sheet1.xml")
    {
        using var stream = File.OpenRead(xlsxPath);
        return ReadSheetXml(stream, entryName);
    }

    public static string ReadSheetXml(Stream xlsx, string entryName = "xl/worksheets/sheet1.xml")
    {
        xlsx.Seek(0, SeekOrigin.Begin);
        using var zip = new ZipArchive(xlsx, ZipArchiveMode.Read, leaveOpen: true);
        var entry = zip.GetEntry(entryName);
        Assert.NotNull(entry);

        // the raw text on purpose: loading the part into an XDocument and saving it again would change its markup
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    /// <summary>
    /// The worksheet root declares each namespace once and nothing below it makes a declaration that is in scope already (the
    /// same prefix bound to the same namespace). The rows are not indented and the cells still belong to the SpreadsheetML
    /// namespace without a declaration of their own.
    /// </summary>
    public static void AssertCompact(string sheetXml, int minimumCells)
    {
        var rootStart = sheetXml.IndexOf("<worksheet", StringComparison.Ordinal);
        Assert.True(rootStart >= 0, "The part has no <worksheet> root");

        var rootEnd = sheetXml.IndexOf('>', rootStart);
        var rootDeclarations = Declaration.Matches(sheetXml.Substring(rootStart, rootEnd - rootStart))
            .Select(m => (Prefix: m.Groups["prefix"].Value, Uri: m.Groups["uri"].Value))
            .ToList();

        // the SpreadsheetML namespace may be bound to the default namespace and to a prefix, a sheet that is rewritten by MergeSameCells has both
        var declaredTwice = rootDeclarations.Where(d => d.Uri != MainUri).GroupBy(d => d.Uri).FirstOrDefault(g => g.Count() > 1);
        if (declaredTwice is not null)
            Assert.Fail($"The worksheet root declares {declaredTwice.Key} more than once, with the prefixes: {string.Join(", ", declaredTwice.Select(d => d.Prefix))}");

        var body = sheetXml.Substring(rootEnd + 1);

        // a raw '>' is always a tag delimiter, so a blank in front of it is what a removed declaration left behind
        var blank = body.IndexOf(" >", StringComparison.Ordinal);
        if (blank >= 0)
            Assert.Fail($"A tag ends with a blank where a declaration was removed: ...{Excerpt(body, blank)}...");

        var sheetData = SheetData.Match(sheetXml);
        Assert.True(sheetData.Success, "The part has no <sheetData>");
        var lineBreak = LineBreakBetweenTags.Match(sheetData.Value);
        if (lineBreak.Success)
            Assert.Fail($"The rows are indented, there is a line break between two tags: ...{Excerpt(sheetData.Value, lineBreak.Index)}...");

        // loading proves the part is still well formed: a prefix that is not declared anymore would throw
        var document = XDocument.Parse(sheetXml);
        AssertNoRepeatedDeclarations(document.Root!, new Dictionary<string, string>());

        var cells = document.Descendants(Main + "c").Count();
        Assert.True(cells >= minimumCells, $"Expected at least {minimumCells} cells in the SpreadsheetML namespace, found {cells}");
        Assert.Equal(CellStartTag.Matches(sheetXml).Count, cells);
    }

    // a declaration repeats the one that is in scope when it binds the same prefix ("" is the default namespace) to the same namespace
    private static void AssertNoRepeatedDeclarations(XElement element, Dictionary<string, string> inherited)
    {
        var scope = inherited;
        foreach (var attribute in element.Attributes().Where(a => a.IsNamespaceDeclaration))
        {
            var prefix = attribute.Name.Namespace == XNamespace.Xmlns ? attribute.Name.LocalName : string.Empty;
            if (inherited.TryGetValue(prefix, out var uri) && uri == attribute.Value)
                Assert.Fail($"A declaration of {attribute.Value} for the prefix '{prefix}' on <{element.Name.LocalName} r=\"{element.Attribute("r")?.Value}\"> repeats the one that is in scope");

            if (ReferenceEquals(scope, inherited))
                scope = new Dictionary<string, string>(inherited);

            scope[prefix] = attribute.Value;
        }

        foreach (var child in element.Elements())
            AssertNoRepeatedDeclarations(child, scope);
    }

    private static string Excerpt(string text, int index)
    {
        var start = Math.Max(0, index - 60);
        return text.Substring(start, Math.Min(text.Length - start, 140));
    }
}
