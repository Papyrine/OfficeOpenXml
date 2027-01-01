using DW = OfficeOpenXml.Drawing.Wordprocessing;
using W = OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Word;

/// <summary>
/// The document-scoped counters and side parts: image relationships, drawing ids, bookmark ids,
/// footnotes, and the document properties.
/// </summary>
/// <remarks>
/// Every one of these is a number that has to be unique across the whole document and has to
/// continue past whatever an opened document already contains. Keeping them here is what stops a
/// second call adding content that silently takes over the first call's ids.
/// </remarks>
public sealed partial class Document
{
    int nextImageIndex;
    bool linkIdsAreRead;
    uint? lastDrawingId;
    int nextBookmarkId = -1;
    int nextFootnoteId = -1;
    int nextEndnoteId = -1;

    // The body of every footnote added, kept so that a flush reaches it. The content callback is
    // handed the container, and is free to hold on to it or to a paragraph or table it adds there
    // and carry on after AddFootnote returns — formatting set then has to land like anywhere else.
    readonly List<FootnoteBody> footnoteBodies = [];

    /// <summary>
    /// The next free <c>rImage{n}</c> relationship id on <paramref name="part"/>.
    /// </summary>
    /// <remarks>
    /// Pinned rather than generated, so the same content produces the same package on every
    /// machine and a byte comparison between two runs stays meaningful. An id the part already
    /// uses is skipped rather than taken: an opened document, or content another library appended,
    /// can hold <c>rImage1</c> already, and adding a part under an id in use silently replaces the
    /// picture that was there. One counter serves every part — main, headers, footers, notes — so
    /// an id names one picture across the whole document.
    /// </remarks>
    internal string NextImageRelationshipId(OpenXmlPartContainer part)
    {
        string id;
        do
        {
            id = "rImage" + (++nextImageIndex).ToString(CultureInfo.InvariantCulture);
        }
        while (PartRelationships.IsIdInUse(part, id));

        return id;
    }

    /// <summary>
    /// Adds the relationship of a link to a web address, to the part <paramref name="element"/> is in.
    /// </summary>
    /// <remarks>
    /// The id has to be free in every part, not only in this one. A paragraph that is not in the
    /// document yet gets its relationship on the main part, and when it lands in a header that has
    /// the same id already, <see cref="PartRelationships.MoveInto"/> takes that for its own and the
    /// link opens the wrong address. The package counts on from the ids it has read, and only reads
    /// those of a part when something asks for them. So in an opened document, the first link asks.
    /// </remarks>
    internal HyperlinkRelationship AddLinkRelationship(OpenXmlElement element, Uri uri)
    {
        if (!linkIdsAreRead)
        {
            linkIdsAreRead = true;
            foreach (var part in MainPart.Parts)
            {
                _ = part.OpenXmlPart.HyperlinkRelationships.Any();
            }
        }

        return PartRelationships.OwnerOf(element, this).AddHyperlinkRelationship(uri, true);
    }

    /// <summary>
    /// Drawing ids have to be unique within the document, and Word treats zero as unset.
    /// </summary>
    /// <remarks>
    /// The first call scans for the largest id already there and continues past it, so an opened
    /// document's pictures, and drawings appended as raw elements before the first picture is
    /// added, keep their ids to themselves.
    /// </remarks>
    internal uint NextDrawingId()
    {
        var next = (lastDrawingId ?? LargestDrawingId()) + 1;
        lastDrawingId = next;
        return next;
    }

    // The id is unique across the document rather than per part, so every part that can hold a
    // drawing is looked at, not just the body.
    uint LargestDrawingId() =>
        Stories
            .SelectMany(_ => _.Descendants<DW.DocProperties>())
            .Select(_ => _.Id?.Value ?? 0)
            .DefaultIfEmpty(0U)
            .Max();

    /// <summary>
    /// The next free id for a bookmark, a tracked change or a protected range.
    /// </summary>
    /// <remarks>
    /// These are all annotations with a <c>w:id</c>, and they can be in a header or a note as well
    /// as in the body.
    /// </remarks>
    internal int NextBookmarkId()
    {
        if (nextBookmarkId < 0)
        {
            nextBookmarkId = (Stories
                .SelectMany(_ => _.Descendants())
                .Select(MarkupImporter.AnnotationId)
                .Max() ?? -1) + 1;
        }

        return nextBookmarkId++;
    }

    /// <summary>
    /// Adds a footnote and returns its id, for the reference mark to point at.
    /// </summary>
    internal int AddFootnote(Action<BlockContainer> content)
    {
        var footnotes = RequireFootnotesPart().Footnotes!;
        var id = NextFootnoteId();
        var footnote = new W.Footnote
        {
            Id = id
        };
        footnotes.AppendChild(footnote);

        Styles.EnsureBuiltIn(BuiltInStyle.FootnoteText);
        var container = new FootnoteBody(footnote, this);
        footnoteBodies.Add(container);
        var paragraph = container.AddParagraph();
        paragraph.Style("FootnoteText");
        // The mark that numbers the note itself, as distinct from the reference in the body text.
        paragraph.AppendElement(
            new W.Run(new W.FootnoteReferenceMark())
            {
                RunProperties = new()
                {
                    RunStyle = new()
                    {
                        Val = "FootnoteReference"
                    }
                }
            });
        paragraph.AddRun(" ");
        content(container);
        return id;
    }

    void FlushFootnotes()
    {
        foreach (var footnoteBody in footnoteBodies)
        {
            footnoteBody.Flush();
        }
    }

    internal int NextFootnoteId()
    {
        if (nextFootnoteId < 0)
        {
            nextFootnoteId = LargestNoteId(MainPart.FootnotesPart?.Footnotes) + 1;
        }

        return nextFootnoteId++;
    }

    internal int NextEndnoteId()
    {
        if (nextEndnoteId < 0)
        {
            nextEndnoteId = LargestNoteId(MainPart.EndnotesPart?.Endnotes) + 1;
        }

        return nextEndnoteId++;
    }

    static int LargestNoteId(OpenXmlPartRootElement? notes) =>
        (int) (notes?
            .Elements<W.FootnoteEndnoteType>()
            .Select(_ => _.Id?.Value ?? 0)
            .Append(0)
            .Max() ?? 0);

    // Word expects the two special notes with ids 0 and -1 to be present; a footnotes part without
    // them opens as a document with a missing separator line.
    internal FootnotesPart RequireFootnotesPart()
    {
        if (MainPart.FootnotesPart is { Footnotes: not null } existing)
        {
            return existing;
        }

        var part = MainPart.FootnotesPart ?? MainPart.AddNewPart<FootnotesPart>("rFootnotes");
        part.Footnotes = new(
            new W.Footnote(
                new W.Paragraph(
                    new W.Run(new W.SeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.Separator,
                Id = -1
            },
            new W.Footnote(
                new W.Paragraph(
                    new W.Run(new W.ContinuationSeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.ContinuationSeparator,
                Id = 0
            });
        return part;
    }

    internal EndnotesPart RequireEndnotesPart()
    {
        if (MainPart.EndnotesPart is { Endnotes: not null } existing)
        {
            return existing;
        }

        var part = MainPart.EndnotesPart ?? MainPart.AddNewPart<EndnotesPart>("rEndnotes");
        part.Endnotes = new(
            new W.Endnote(
                new W.Paragraph(
                    new W.Run(new W.SeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.Separator,
                Id = -1
            },
            new W.Endnote(
                new W.Paragraph(
                    new W.Run(new W.ContinuationSeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.ContinuationSeparator,
                Id = 0
            });
        return part;
    }

    sealed class FootnoteBody(W.Footnote footnote, Document document) :
        BlockContainer(footnote, document);

    /// <summary>
    /// The document's metadata — title, author, and the rest of what a file's properties dialog
    /// shows.
    /// </summary>
    public DocumentProperties Properties =>
        field ??= new(package);
}
