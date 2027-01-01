using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;
using W14 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// Appends one document to another.
/// </summary>
/// <remarks>
/// Everything is done on copies of the elements of the source, before they are added: each
/// reference in them, to a style, a list, a picture or a note, is changed to the one in the target.
/// What is referred to is added on the way, so what the content doesn't use stays behind.
/// </remarks>
sealed class DocumentAppender
{
    readonly Document target;
    readonly MainDocumentPart source;
    readonly ThemeFlattener flattener;
    readonly PartCopier parts;
    readonly ListImporter lists;
    readonly StyleImporter styles;
    readonly DivImporter divs;
    readonly MarkupImporter markup;
    readonly ShapeImporter shapes;
    readonly CommentImporter comments;
    readonly NoteImporter notes;
    readonly SectionImporter sections;
    readonly List<OpenXmlElement> rewritten = [];

    internal DocumentAppender(Document target, MainDocumentPart source, AppendOptions options)
    {
        this.target = target;
        this.source = source;

        var main = target.MainPart;
        var keepLook = options.Styles == AppendStyles.KeepLook;
        var targetTheme = new ThemeLook(main);
        // With the styles of the target come its fonts and colours.
        var sourceTheme = keepLook ? new(source) : targetTheme;
        flattener = new(sourceTheme, targetTheme, keepLook ? CharacterGrid.Between(source, main) : CharacterGrid.None);
        var defaults = keepLook
            ? DefaultsDifference.Between(source, sourceTheme, flattener, main, targetTheme)
            : DefaultsDifference.None;

        var used = UsedNames.In(target);
        parts = new(source, main, flattener);
        shapes = new(target, used.Shapes);
        lists = new(target, source, flattener, parts, shapes);
        styles = new(target, source, keepLook, flattener, defaults, lists, used.DanglingStyles);
        divs = new(target, source);
        markup = new(target, used);
        comments = new(target, source, Rewrite);
        notes = new(target, source, Rewrite);
        sections = new(target, source, options, Rewrite);
    }

    internal void Append()
    {
        if (source.Document?.Body is not { } body ||
            body.ChildElements.All(_ => _ is W.SectionProperties))
        {
            return;
        }

        if (target.Body.Element.ChildElements.All(_ => _ is W.SectionProperties))
        {
            SettingsImporter.Import(source, target);
            CopyBackground();
        }

        var content = (W.Body) body.CloneNode(true);
        Rewrite(content, source, target.MainPart);
        sections.CopyHeaders(content);

        // Now every style, list and name that is used is known.
        styles.Finish();
        comments.Finish();
        FollowNewNames();
        MergeNamespaces(content);
        FontImporter.Import(source, target, parts);
        sections.Append(content);
    }

    void CopyBackground()
    {
        if (source.Document?.DocumentBackground is not { } background ||
            target.Root.DocumentBackground != null)
        {
            return;
        }

        var copy = (W.DocumentBackground) background.CloneNode(true);
        Rewrite(copy, source, target.MainPart);
        target.Root.DocumentBackground = copy;
    }

    // For the content of every part, which is why the parts are passed: an id of a relationship only
    // means something in the part it is in.
    void Rewrite(OpenXmlElement root, OpenXmlPart from, OpenXmlPart to)
    {
        flattener.Apply(root);
        // A copy, because this also adds and removes elements.
        foreach (var element in root.Descendants().Prepend(root).ToList())
        {
            // Replaced or removed by one that came before it.
            if (element.Parent == null &&
                element != root)
            {
                continue;
            }

            switch (element)
            {
                // The sections bring these.
                case W.HeaderFooterReferenceType:
                    continue;
                case W.Paragraph paragraph:
                    styles.Apply(paragraph);
                    break;
                case W.Table table:
                    styles.Apply(table);
                    break;
                case W.RunStyle style:
                    Rename(style, W.StyleValues.Character);
                    break;
                // The style of the paragraph or table itself was set with it. This is the one it had
                // before a tracked change.
                case W.ParagraphStyleId {Parent: not W.ParagraphProperties} style:
                    Rename(style, styles.Map(style.Val?.Value, W.StyleValues.Paragraph));
                    break;
                case W.TableStyle {Parent: not W.TableProperties} style:
                    Rename(style, W.StyleValues.Table);
                    break;
                case W.NumberingId {Val.Value: var id} list:
                    list.Val = lists.Map(id);
                    break;
                case W.DivId block:
                    if (divs.Map(block.Val?.Value) is { } blockId)
                    {
                        block.Val = blockId;
                    }
                    else
                    {
                        block.Remove();
                    }

                    break;
                case W.FootnoteReference reference:
                    notes.Apply(reference);
                    break;
                case W.EndnoteReference reference:
                    notes.Apply(reference);
                    break;
                case W.CommentRangeStart {Id.Value: { } id} start:
                    start.Id = comments.Map(id);
                    break;
                case W.CommentRangeEnd {Id.Value: { } id} end:
                    end.Id = comments.Map(id);
                    break;
                case W.CommentReference {Id.Value: { } id} reference:
                    reference.Id = comments.MapMark(id);
                    break;
            }

            markup.Apply(element);
            shapes.Apply(element, to);
            parts.Apply(element, from, to);
        }

        rewritten.Add(root);
    }

    void Rename(W.String253Type style, W.StyleValues type) =>
        Rename(style, styles.Map(style.Val?.Value, type));

    static void Rename(OpenXmlElement style, string? id)
    {
        switch (style)
        {
            case W.String253Type name when id != null:
                name.Val = id;
                break;
            case W.StringType name when id != null:
                name.Val = id;
                break;
            default:
                style.Remove();
                break;
        }
    }

    // Once everything was added, because a field can name a style or bookmark that comes after it,
    // and a text box the one after it.
    void FollowNewNames()
    {
        var fields = new FieldRewriter(markup.NewBookmark, styles.NewName);
        foreach (var root in rewritten)
        {
            fields.Apply(root);
            shapes.Follow(root);
        }
    }

    void MergeNamespaces(W.Body content)
    {
        NamespaceImporter.Merge(source.Document, target.Root, content.ChildElements);
        if (styles.Any)
        {
            var root = target.Styles.Element;
            NamespaceImporter.Merge(source.StyleDefinitionsPart?.Styles, root, []);
            // The difference between the defaults can have these without the source naming them.
            if (root.Descendants<W14.Ligatures>().FirstOrDefault() is { } ligatures)
            {
                NamespaceImporter.Ignore(root, ligatures.Prefix, ligatures.NamespaceUri);
            }
        }

        if (lists.Any)
        {
            NamespaceImporter.Merge(source.NumberingDefinitionsPart?.Numbering, target.Numbering.RequireRoot(), []);
        }
    }
}
