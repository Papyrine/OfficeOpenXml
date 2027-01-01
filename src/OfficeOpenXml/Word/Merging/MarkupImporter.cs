using OfficeOpenXml.Word;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using W = OfficeOpenXml.Wordprocessing;
using W15 = OfficeOpenXml.Office2013.Word;
using WPS = OfficeOpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// Gives bookmarks, tracked changes, drawings, content controls and paragraphs that are appended
/// ids and names that are free.
/// </summary>
sealed class MarkupImporter(Document target, UsedNames used)
{
    const string wordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const int longestBookmark = 40;

    readonly Dictionary<(string Group, string Id), string> ids = [];
    readonly Dictionary<string, string> bookmarks = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> kept = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> removed = [];
    readonly ushort firstTextBox = used.LargestTextBox;

    /// <summary>
    /// The name that a bookmark got, or null when it kept its own.
    /// </summary>
    internal string? NewBookmark(string name) =>
        bookmarks.TryGetValue(name, out var renamed) ? renamed : null;

    internal void Apply(OpenXmlElement element)
    {
        switch (element)
        {
            case W.Paragraph { ParagraphId.Value: { } id } paragraph:
                if (Unique(id) is { } paragraphId)
                {
                    paragraph.ParagraphId = paragraphId;
                }

                break;
            case W.TableRow { ParagraphId.Value: { } id } row:
                if (Unique(id) is { } rowId)
                {
                    row.ParagraphId = rowId;
                }

                break;
            case DW.DocProperties properties:
                properties.Id = target.NextDrawingId();
                break;
            case W.SdtId { Val.Value: var id } control:
                control.Val = UniqueControl(id);
                break;
            // The part with the data stays behind, and the target can have one with the same id:
            // the title of the document, for instance. Word would show that in place of the text.
            case W.DataBinding or W15.DataBinding:
                element.Remove();
                break;
            case W.BookmarkStart bookmark:
                Apply(bookmark);
                break;
            case W.BookmarkEnd { Id.Value: { } id } when removed.Contains(id):
                element.Remove();
                break;
            case WPS.TextBoxInfo2 { Id.Value: var id } box:
                box.Id = (ushort) (firstTextBox + id);
                break;
            case WPS.LinkedTextBox { Id.Value: var id } box:
                box.Id = (ushort) (firstTextBox + id);
                break;
            default:
                if (element.NamespaceUri == wordNamespace &&
                    GroupOf(element.LocalName) is { } group)
                {
                    MapId(element, group);
                }

                break;
        }
    }

    void Apply(W.BookmarkStart bookmark)
    {
        var name = bookmark.Name?.Value;
        // Where the document was last edited. Word keeps one of these.
        if (name == "_GoBack")
        {
            if (bookmark.Id?.Value is { } id)
            {
                removed.Add(id);
            }

            bookmark.Remove();
            return;
        }

        MapId(bookmark, "bookmark");
        // A document can have the same bookmark twice: a text box is there once for Word and once
        // for programs that don't know its kind.
        if (name == null ||
            kept.Contains(name))
        {
            return;
        }

        if (!bookmarks.ContainsKey(name) &&
            used.Bookmarks.Add(name))
        {
            kept.Add(name);
            return;
        }

        if (!bookmarks.TryGetValue(name, out var renamed))
        {
            renamed = UniqueBookmark(name);
            bookmarks.Add(name, renamed);
        }

        bookmark.Name = renamed;
    }

    string UniqueBookmark(string name)
    {
        for (var number = 2;; number++)
        {
            var suffix = "_" + number.ToString(CultureInfo.InvariantCulture);
            var start = name.Length + suffix.Length > longestBookmark
                ? name.Substring(0, longestBookmark - suffix.Length)
                : name;
            if (used.Bookmarks.Add(start + suffix))
            {
                return start + suffix;
            }
        }
    }

    // Both ends of a range have the same id, and it doesn't matter what other kinds have.
    static string? GroupOf(string name) =>
        name switch
        {
            "bookmarkStart" or "bookmarkEnd" => "bookmark",
            "moveFromRangeStart" or "moveFromRangeEnd" => "moveFrom",
            "moveToRangeStart" or "moveToRangeEnd" => "moveTo",
            "customXmlInsRangeStart" or "customXmlInsRangeEnd" => "customXmlIns",
            "customXmlDelRangeStart" or "customXmlDelRangeEnd" => "customXmlDel",
            "customXmlMoveFromRangeStart" or "customXmlMoveFromRangeEnd" => "customXmlMoveFrom",
            "customXmlMoveToRangeStart" or "customXmlMoveToRangeEnd" => "customXmlMoveTo",
            "permStart" or "permEnd" => "perm",
            "ins" or
                "del" or
                "moveFrom" or
                "moveTo" or
                "rPrChange" or
                "pPrChange" or
                "sectPrChange" or
                "tblPrChange" or
                "tblPrExChange" or
                "trPrChange" or
                "tcPrChange" or
                "tblGridChange" or
                "cellIns" or
                "cellDel" or
                "cellMerge" or
                "numberingChange" => "change",
            _ => null
        };

    /// <summary>
    /// The id of a bookmark, a tracked change or a protected range, or null for other elements.
    /// </summary>
    internal static int? AnnotationId(OpenXmlElement element)
    {
        if (element.NamespaceUri != wordNamespace ||
            GroupOf(element.LocalName) == null)
        {
            return null;
        }

        foreach (var attribute in element.GetAttributes())
        {
            if (attribute is { LocalName: "id", NamespaceUri: wordNamespace } &&
                int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
            {
                return id;
            }
        }

        return null;
    }

    void MapId(OpenXmlElement element, string group)
    {
        foreach (var attribute in element.GetAttributes())
        {
            if (attribute is not { LocalName: "id", NamespaceUri: wordNamespace, Value: { } id })
            {
                continue;
            }

            if (!ids.TryGetValue((group, id), out var mapped))
            {
                mapped = target.NextBookmarkId().ToString(CultureInfo.InvariantCulture);
                ids.Add((group, id), mapped);
            }

            element.SetAttribute(new(attribute.Prefix, "id", wordNamespace, mapped));
            return;
        }
    }

    // Null when the id is free already.
    string? Unique(string id)
    {
        if (used.ParagraphIds.Add(id))
        {
            return null;
        }

        _ = uint.TryParse(id, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var number);
        string next;
        do
        {
            // The largest one that is allowed is 7FFFFFFF, and zero isn't.
            number = number >= 0x7FFFFFFF ? 1 : number + 1;
            next = number.ToString("X8", CultureInfo.InvariantCulture);
        }
        while (!used.ParagraphIds.Add(next));

        return next;
    }

    int UniqueControl(int id)
    {
        while (!used.ContentControls.Add(id))
        {
            id = id == int.MaxValue ? 1 : id + 1;
        }

        return id;
    }
}
