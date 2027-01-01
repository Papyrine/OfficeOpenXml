using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Adds the footnotes and endnotes of appended content.
/// </summary>
/// <remarks>
/// The lines between the text and the notes are notes of their own, and are once per document. They
/// are those of the first document that has notes.
/// </remarks>
sealed class NoteImporter(Document target, MainDocumentPart source, Action<OpenXmlElement, OpenXmlPart, OpenXmlPart> rewrite)
{
    readonly Dictionary<long, long> footnotes = [];
    readonly Dictionary<long, long> endnotes = [];

    internal void Apply(W.FootnoteReference reference)
    {
        if (reference.Id?.Value is not { } id)
        {
            return;
        }

        if (!footnotes.TryGetValue(id, out var mapped))
        {
            var part = target.RequireFootnotesPart();
            mapped = target.NextFootnoteId();
            footnotes.Add(id, mapped);
            Copy<W.Footnote>(id, mapped, source.FootnotesPart, source.FootnotesPart?.Footnotes, part, part.Footnotes!);
        }

        reference.Id = mapped;
    }

    internal void Apply(W.EndnoteReference reference)
    {
        if (reference.Id?.Value is not { } id)
        {
            return;
        }

        if (!endnotes.TryGetValue(id, out var mapped))
        {
            var part = target.RequireEndnotesPart();
            mapped = target.NextEndnoteId();
            endnotes.Add(id, mapped);
            Copy<W.Endnote>(id, mapped, source.EndnotesPart, source.EndnotesPart?.Endnotes, part, part.Endnotes!);
        }

        reference.Id = mapped;
    }

    void Copy<T>(long id, long mapped, OpenXmlPart? from, OpenXmlPartRootElement? fromRoot, OpenXmlPart to, OpenXmlPartRootElement toRoot)
        where T : W.FootnoteEndnoteType
    {
        var note = fromRoot?
            .Elements<T>()
            .FirstOrDefault(_ => _.Id?.Value == id);
        if (note == null)
        {
            return;
        }

        if (toRoot.Elements<T>().All(IsSeparator))
        {
            CopySeparator<T>(W.FootnoteEndnoteValues.Separator, from!, fromRoot!, to, toRoot);
            CopySeparator<T>(W.FootnoteEndnoteValues.ContinuationSeparator, from!, fromRoot!, to, toRoot);
        }

        var copy = (T) note.CloneNode(true);
        copy.Id = mapped;
        rewrite(copy, from!, to);
        NamespaceImporter.Merge(fromRoot, toRoot, [copy]);
        toRoot.AppendChild(copy);
    }

    static bool IsSeparator(W.FootnoteEndnoteType note) =>
        note.Type?.Value is { } type &&
        type != W.FootnoteEndnoteValues.Normal;

    // Word only looks at a separator that the settings refer to. Otherwise, it uses a line in the
    // default style of the document, which can have another height in the one it goes to.
    void CopySeparator<T>(W.FootnoteEndnoteValues type, OpenXmlPart from, OpenXmlPartRootElement fromRoot, OpenXmlPart to, OpenXmlPartRootElement toRoot)
        where T : W.FootnoteEndnoteType
    {
        var existing = toRoot
            .Elements<T>()
            .FirstOrDefault(_ => _.Type?.Value == type);
        if (existing?.Id?.Value is not { } id)
        {
            return;
        }

        var stated = Referenced<T>(source.DocumentSettingsPart?.Settings);
        var copy = fromRoot
            .Elements<T>()
            .FirstOrDefault(_ => _.Type?.Value == type && _.Id?.Value is { } separator && stated.Contains(separator))?
            .CloneNode(true);
        if (copy == null)
        {
            copy = existing.CloneNode(false);
            copy.AppendChild(
                new W.Paragraph(
                    new W.Run(
                        type == W.FootnoteEndnoteValues.Separator
                            ? new W.SeparatorMark()
                            : new W.ContinuationSeparatorMark())));
        }

        rewrite(copy, from, to);
        existing.RemoveAllChildren();
        foreach (var block in copy.ChildElements.ToList())
        {
            block.Remove();
            existing.AppendChild(block);
        }

        var settings = target.RequireSettings();
        if (!Referenced<T>(settings).Contains(id))
        {
            Refer<T>(settings, id);
        }
    }

    static List<long> Referenced<T>(W.Settings? settings)
        where T : W.FootnoteEndnoteType
    {
        OpenXmlCompositeElement? properties = typeof(T) == typeof(W.Footnote)
            ? settings?.GetFirstChild<W.FootnoteDocumentWideProperties>()
            : settings?.GetFirstChild<W.EndnoteDocumentWideProperties>();
        return properties == null
            ? []
            : [.. properties
                .Elements<W.FootnoteEndnoteSeparatorReferenceType>()
                .Select(_ => _.Id?.Value)
                .OfType<long>()];
    }

    static void Refer<T>(W.Settings settings, long id)
        where T : W.FootnoteEndnoteType
    {
        if (typeof(T) == typeof(W.Footnote))
        {
            SchemaOrder.Add(
                Properties<W.FootnoteDocumentWideProperties>(settings),
                new W.FootnoteSpecialReference
                {
                    Id = id
                });
        }
        else
        {
            SchemaOrder.Add(
                Properties<W.EndnoteDocumentWideProperties>(settings),
                new W.EndnoteSpecialReference
                {
                    Id = id
                });
        }
    }

    static T Properties<T>(W.Settings settings)
        where T : OpenXmlCompositeElement, new()
    {
        if (settings.GetFirstChild<T>() is { } existing)
        {
            return existing;
        }

        var properties = new T();
        SchemaOrder.Place(settings, properties);
        return properties;
    }
}
