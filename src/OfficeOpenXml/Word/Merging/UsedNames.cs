using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;
using WPS = OfficeOpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// The names and ids that are taken in the document that another is appended to.
/// </summary>
sealed class UsedNames
{
    /// <summary>
    /// Names of bookmarks. Word ignores the case of them.
    /// </summary>
    internal HashSet<string> Bookmarks { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The <c>w14:paraId</c> of paragraphs and table rows, which comments refer to.
    /// </summary>
    internal HashSet<string> ParagraphIds { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The ids of content controls.
    /// </summary>
    internal HashSet<int> ContentControls { get; } = [];

    /// <summary>
    /// The ids of shapes that are written as VML.
    /// </summary>
    internal HashSet<string> Shapes { get; } = new(StringComparer.Ordinal);

    /// <summary>
    /// Ids of styles that content refers to and that no style has. They are ignored until a style
    /// gets the id.
    /// </summary>
    internal HashSet<string> DanglingStyles { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The largest id of the text boxes that continue in one another.
    /// </summary>
    internal ushort LargestTextBox { get; private set; }

    internal static UsedNames In(Document document)
    {
        var names = new UsedNames();
        foreach (var story in document.Stories)
        {
            foreach (var element in story.Descendants())
            {
                names.Read(element);
            }
        }

        // Pictures for bullets are shapes too.
        foreach (var element in document.MainPart.NumberingDefinitionsPart?.Numbering?.Descendants() ?? [])
        {
            names.Read(element);
        }

        foreach (var style in document.Styles.Element.Elements<W.Style>())
        {
            if (style.StyleId?.Value is { } id)
            {
                names.DanglingStyles.Remove(id);
            }
        }

        return names;
    }

    void Read(OpenXmlElement element)
    {
        switch (element)
        {
            case W.Paragraph { ParagraphId.Value: { } id }:
                ParagraphIds.Add(id);
                break;
            case W.TableRow { ParagraphId.Value: { } id }:
                ParagraphIds.Add(id);
                break;
            case W.BookmarkStart { Name.Value: { } name }:
                Bookmarks.Add(name);
                break;
            case W.SdtId { Val.Value: var id }:
                ContentControls.Add(id);
                break;
            case W.ParagraphStyleId { Val.Value: { } style }:
                DanglingStyles.Add(style);
                break;
            case W.RunStyle { Val.Value: { } style }:
                DanglingStyles.Add(style);
                break;
            case W.TableStyle { Val.Value: { } style }:
                DanglingStyles.Add(style);
                break;
            case WPS.TextBoxInfo2 { Id.Value: var id }:
                LargestTextBox = Math.Max(LargestTextBox, id);
                break;
            case WPS.LinkedTextBox { Id.Value: var id }:
                LargestTextBox = Math.Max(LargestTextBox, id);
                break;
            default:
                if (ShapeImporter.IdOf(element) is { } shape)
                {
                    Shapes.Add(shape);
                }

                break;
        }
    }
}
