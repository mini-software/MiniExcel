namespace MiniExcelLib.OpenXml.Templates;

internal partial class OpenXmlTemplate
{
    // The rows of a sheet are rendered as text that is written with WriteRaw into a worksheet whose root declares the namespaces.
    // XLinq declares the namespaces of a node that it serializes on its own, e.g. on each cell of a row, unless the writer it
    // uses has them in scope already (https://github.com/mini-software/MiniExcel/issues/1088). So the rows are serialized, and
    // parsed again where they are modified, inside an element that declares what the output declares where the rows are
    // written (the worksheet, then its sheetData): the text that is rendered from the cells does not declare them again and
    // does not have to be cleaned afterwards.
    private XElement? _rowScope;
    private string _rowScopeStartTag = string.Empty;
    private string _rowScopeEndTag = string.Empty;

    // the declarations of the sheetData that the worksheet does not make already, they are written on <sheetData>
    private List<XAttribute> _sheetDataDeclarations = [];

    // no indentation, and a declaration that a child repeats from the scope is left out
    private const SaveOptions ScopeSaveOptions = SaveOptions.DisableFormatting | SaveOptions.OmitDuplicateNamespaces;

    private XElement RowScope => _rowScope ?? throw new InvalidOperationException("The namespaces of the rows are set when a sheet is written.");

    private void SetRowScope(XElement worksheet, XElement sheetData)
    {
        var scope = new XElement(SpreadsheetNs + "scope");

        foreach (var declaration in GetPrefixDeclarations(worksheet))
            scope.Add(new XAttribute(declaration.Name, declaration.Value));

        // a declaration that repeats a prefix and namespace of the worksheet is left out, the others are written on <sheetData>
        _sheetDataDeclarations = [];
        foreach (var declaration in GetPrefixDeclarations(sheetData))
        {
            if (scope.Attribute(declaration.Name)?.Value == declaration.Value)
                continue;

            scope.SetAttributeValue(declaration.Name, declaration.Value);
            _sheetDataDeclarations.Add(new XAttribute(declaration.Name, declaration.Value));
        }

        // the default namespace comes last: XLinq prefers the declaration made last, and the elements get no prefix
        scope.Add(new XAttribute("xmlns", Schemas.SpreadsheetmlXmlMain));
        _rowScope = scope;

        // what surrounds the rows when they are parsed: the scope with a child, split around it
        var probe = new XElement(scope);
        probe.Add(new XElement(SpreadsheetNs + "row"));

        var xml = probe.ToString(ScopeSaveOptions);
        _rowScopeStartTag = xml.Substring(0, GetContentStart(xml));
        _rowScopeEndTag = xml.Substring(GetContentEnd(xml));
    }

    private static IEnumerable<XAttribute> GetPrefixDeclarations(XElement element) =>
        element.Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.Namespace == XNamespace.Xmlns);

    // The start tag (without its '>') and the end tag of a row, serialized in the scope so that the namespaces of the attributes
    // are kept and their values escaped. The attribute r without a namespace is the row index and is written on its own.
    private (string StartTag, string EndTag) SerializeRowTags(XElement row)
    {
        // an empty string as the content: the element has an end tag of its own
        var tag = new XElement(row.Name, string.Empty);

        foreach (var attribute in row.Attributes())
        {
            if (attribute.Name == "r" || (attribute.IsNamespaceDeclaration && IsDeclaredByScope(attribute)))
                continue;

            tag.Add(attribute);
        }

        var scope = new XElement(RowScope);
        scope.Add(tag);

        // a row with another default namespace needs a prefix for its own name, which XLinq does not make up for an element
        if (tag.Attribute("xmlns") is not null && tag.GetPrefixOfNamespace(SpreadsheetNs) is null)
            tag.Add(new XAttribute(XNamespace.Xmlns + GetUnusedPrefix(tag), Schemas.SpreadsheetmlXmlMain));

        var xml = SerializeRows(scope);

        // XLinq escapes the '<' of the values of the attributes
        var endTagStart = xml.LastIndexOf("</", StringComparison.Ordinal);
        return (xml.Substring(0, endTagStart - 1), xml.Substring(endTagStart));
    }

    // a prefix that the scope and the row do not declare: the cells are serialized apart from the tag and cannot refer to it
    private static string GetUnusedPrefix(XElement element)
    {
        var prefix = "x";
        for (var i = 1; element.GetNamespaceOfPrefix(prefix) is not null; i++)
            prefix = "x" + i;

        return prefix;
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
            if (!declaration.IsNamespaceDeclaration || IsDeclaredByScope(declaration))
                continue;

            scope.SetAttributeValue(declaration.Name, declaration.Value);

            // the scope is an element of its default namespace
            if (declaration.Name.Namespace != XNamespace.Xmlns)
                scope.Name = XNamespace.Get(declaration.Value) + scope.Name.LocalName;
        }

        // a prefix that the row binds to the namespace of the worksheet must not be preferred to the default namespace
        if (scope.Attribute("xmlns") is { NextAttribute: not null } defaultDeclaration)
        {
            defaultDeclaration.Remove();
            scope.Add(defaultDeclaration);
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

    // a declaration of the template, e.g. on a row, that the output makes already: the same prefix bound to the same namespace
    private bool IsDeclaredByScope(XAttribute declaration)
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
