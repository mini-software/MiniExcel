namespace MiniExcelLib.OpenXml.Templates;

internal partial class OpenXmlTemplate
{
    // The rows of a sheet are rendered as text that is written with WriteRaw into a worksheet whose root declares the namespaces.
    // XLinq declares the namespaces of a node that it serializes on its own, e.g. on each cell of a row, unless the writer it
    // uses has them in scope already (https://github.com/mini-software/MiniExcel/issues/1088). So the rows are serialized, and
    // parsed again where they are modified, inside an element that declares what the worksheet declares: the text that is
    // rendered from the cells does not declare them again and does not have to be cleaned afterwards.
    private XElement? _rowScope;
    private string _rowScopeStartTag = string.Empty;
    private string _rowScopeEndTag = string.Empty;

    // no indentation, and a declaration that a child repeats from the scope is left out
    private const SaveOptions ScopeSaveOptions = SaveOptions.DisableFormatting | SaveOptions.OmitDuplicateNamespaces;

    private XElement RowScope => _rowScope ?? throw new InvalidOperationException("The namespaces of the rows are set when a sheet is written.");

    private void SetRowScope(XElement worksheet)
    {
        var scope = new XElement(SpreadsheetNs + "scope");

        foreach (var declaration in worksheet.Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.Namespace == XNamespace.Xmlns))
            scope.Add(new XAttribute(declaration.Name, declaration.Value));

        // the elements of the sheet are always written in the default namespace, which the writer declares for the worksheet
        scope.Add(new XAttribute("xmlns", Schemas.SpreadsheetmlXmlMain));
        _rowScope = scope;

        // what surrounds the rows when they are parsed: the scope with a child, split around it
        var probe = new XElement(scope);
        probe.Add(new XElement(SpreadsheetNs + "row"));

        var xml = probe.ToString(ScopeSaveOptions);
        _rowScopeStartTag = xml.Substring(0, GetContentStart(xml));
        _rowScopeEndTag = xml.Substring(GetContentEnd(xml));
    }

    // the nodes of a row (or the rows) as text, without the declarations of the namespaces of the worksheet and without indentation
    private string SerializeRows(IEnumerable<XNode> nodes)
    {
        var scope = new XElement(RowScope);
        scope.Add(nodes);
        return SerializeRows(scope);
    }

    // the children of a row as text. The children are serialized apart from their row, so the declarations that the row makes
    // itself (xmlns="" for instance) must be in the scope too: a child that declares the namespace of the worksheet again
    // would lose that declaration, as a repeat, and move out of the namespace of the worksheet. The declarations of the
    // template that the worksheet makes already are not in the scope.
    private string SerializeRowContent(XElement row)
    {
        var scope = new XElement(RowScope);

        foreach (var declaration in row.Attributes())
        {
            if (!declaration.IsNamespaceDeclaration || IsDeclaredByWorksheet(declaration))
                continue;

            scope.SetAttributeValue(declaration.Name, declaration.Value);

            // the scope is an element of its default namespace
            if (declaration.Name.Namespace != XNamespace.Xmlns)
                scope.Name = XNamespace.Get(declaration.Value) + scope.Name.LocalName;
        }

        scope.Add(row.Nodes());
        return SerializeRows(scope);
    }

    // the content of a scope that was returned by ParseRows
    private static string SerializeRows(XElement scope)
    {
        var xml = scope.ToString(ScopeSaveOptions);

        var start = GetContentStart(xml);
        var end = GetContentEnd(xml);
        return end <= start ? string.Empty : xml.Substring(start, end - start);
    }

    // the scope is returned, with the nodes that were parsed as its content, so that they are in the namespaces of the worksheet
    private XElement ParseRows(string xml)
    {
        _ = RowScope;
        return XElement.Parse(_rowScopeStartTag + xml + _rowScopeEndTag);
    }

    // a declaration of the template, e.g. on a row, that the worksheet declares in the same way already
    private bool IsDeclaredByWorksheet(XAttribute declaration)
    {
        var ns = declaration.Name.Namespace == XNamespace.Xmlns
            ? RowScope.GetNamespaceOfPrefix(declaration.Name.LocalName)
            : SpreadsheetNs;

        return ns?.NamespaceName == declaration.Value;
    }

    // the start tag of the scope has no '>' in it, XLinq escapes the ones of the values of the attributes
    private static int GetContentStart(string xml) => xml.IndexOf('>') + 1;

    private static int GetContentEnd(string xml) => xml.LastIndexOf("</", StringComparison.Ordinal);
}
