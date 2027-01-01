using W = OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Word;

/// <summary>
/// Appending another document.
/// </summary>
public sealed partial class Document
{
    /// <summary>
    /// Adds the whole of another document to the end of this one.
    /// </summary>
    /// <remarks>
    /// Each section keeps its page size, orientation, margins, columns, headers and footers. What the
    /// content uses comes along: styles, lists, pictures, charts, links, footnotes, endnotes,
    /// comments and tracked changes. With the default options, the appended document also keeps its
    /// fonts, spacing and colours, whatever this document has as its defaults.
    /// <para>
    /// Word stores a few things once per document, and there this document's apply: the compatibility
    /// mode, the distance of the default tab stops, mirrored margins, the page background,
    /// hyphenation, the lines above notes, document properties and macros. A new document that has no
    /// content yet takes the settings and the background of the first one that is appended, apart
    /// from the compatibility mode.
    /// </para>
    /// <para>
    /// The appended document is only read, and can be closed after this.
    /// </para>
    /// </remarks>
    /// <param name="source">
    /// The document to add. It can be a view of a document that is still being built, this one
    /// included.
    /// </param>
    /// <param name="options">How to add it, or null for the defaults.</param>
    public void Append(DocumentView source, AppendOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(source);

        // Parts are copied as they are stored, and what is being built may not be stored yet.
        using var saved = source.Builder is { } builder ? DocumentView.Open(builder.ToArray()) : null;

        Flush();
        styles?.Flush();
        numbering?.Save();
        new DocumentAppender(this, (saved ?? source).MainPart, options ?? new()).Append();
    }

    /// <summary>
    /// The root of every part that has content.
    /// </summary>
    internal IEnumerable<OpenXmlPartRootElement> Stories
    {
        get
        {
            OpenXmlPartRootElement?[] roots =
            [
                MainPart.Document,
                ..MainPart.HeaderParts.Select(_ => _.Header),
                ..MainPart.FooterParts.Select(_ => _.Footer),
                MainPart.FootnotesPart?.Footnotes,
                MainPart.EndnotesPart?.Endnotes,
                MainPart.WordprocessingCommentsPart?.Comments
            ];
            return roots.OfType<OpenXmlPartRootElement>();
        }
    }

    internal W.Settings RequireSettings()
    {
        var part = MainPart.DocumentSettingsPart ??
                   MainPart.AddNewPart<DocumentSettingsPart>(settingsRelationshipId);
        return part.Settings ??= new();
    }
}
