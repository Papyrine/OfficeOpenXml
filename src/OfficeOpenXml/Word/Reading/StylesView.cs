using W = OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Word;

/// <summary>
/// The style definitions of a document being read.
/// </summary>
public sealed class StylesView :
    IEnumerable<StyleView>
{
    readonly MainDocumentPart main;

    // The styles that were found before. Resolving the formatting of a paragraph looks up its style
    // and each one it is based on, and a template can define hundreds. The styles can change while
    // the document is read, so one from here is checked before it is used. Concurrent, because
    // paragraphs can be resolved in parallel.
    readonly ConcurrentDictionary<string, W.Style> found = new(1, 31);

    internal StylesView(MainDocumentPart main) =>
        this.main = main;

    W.Styles? Root => main.StyleDefinitionsPart?.Styles;

    /// <summary>
    /// The style with this id, or null.
    /// </summary>
    public StyleView? this[string id] => Find(id);

    /// <summary>
    /// The definition of a built-in style, if the document carries one.
    /// </summary>
    public StyleView? this[BuiltInStyle style] => Find(BuiltInStyleDefinitions.IdOf(style));

    /// <summary>
    /// The style with the given id, or null when the document has none.
    /// </summary>
    public StyleView? Find(string id)
    {
        if (Root is not { } root)
        {
            return null;
        }

        if (found.TryGetValue(id, out var known) &&
            known.Parent == root &&
            known.StyleId?.Value == id)
        {
            return new(known);
        }

        foreach (var element in root.Elements<W.Style>())
        {
            if (element.StyleId?.Value == id)
            {
                found[id] = element;
                return new(element);
            }
        }

        return null;
    }

    /// <summary>
    /// Whether the document defines a style with the given id.
    /// </summary>
    public bool Contains(string id) =>
        Find(id) != null;

    /// <summary>
    /// The document defaults — the formatting everything inherits before any style applies.
    /// </summary>
    public IFontView? DefaultFont
    {
        get
        {
            if (Root?.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle is not { } source)
            {
                return null;
            }

            var properties = new W.RunProperties();
            foreach (var child in source.ChildElements)
            {
                properties.AppendChild(child.CloneNode(true));
            }

            var font = new Font();
            font.ReadFrom(properties);
            return font;
        }
    }

    /// <summary>
    /// The paragraph formatting in the document defaults, which every style starts from.
    /// </summary>
    public IParagraphFormatView? DefaultParagraphFormat
    {
        get
        {
            if (Root?.DocDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle is not { } source)
            {
                return null;
            }

            var properties = new W.ParagraphProperties();
            foreach (var child in source.ChildElements)
            {
                properties.AppendChild(child.CloneNode(true));
            }

            var format = new ParagraphFormat();
            format.ReadFrom(properties);
            return format;
        }
    }

    /// <summary>
    /// Every style the document defines.
    /// </summary>
    public IEnumerator<StyleView> GetEnumerator()
    {
        foreach (var element in Root?.Elements<W.Style>() ?? [])
        {
            yield return new(element);
        }
    }

    IEnumerator IEnumerable.GetEnumerator() =>
        GetEnumerator();
}
