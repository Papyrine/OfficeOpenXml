using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Puts appended content behind what is there, in sections that have the page size, headers, footers
/// and endnotes they had in their own document.
/// </summary>
sealed class SectionImporter(
    Document target,
    MainDocumentPart source,
    AppendOptions options,
    Action<OpenXmlElement, OpenXmlPart, OpenXmlPart> rewrite)
{
    readonly Dictionary<string, string?> parts = new(StringComparer.Ordinal);
    readonly HashSet<string> blankParts = new(StringComparer.Ordinal);

    /// <summary>
    /// Copies the headers and footers of the sections in the content.
    /// </summary>
    internal void CopyHeaders(W.Body content)
    {
        foreach (var reference in content.Descendants<W.HeaderFooterReferenceType>().ToList())
        {
            if (reference.Id?.Value is { } id &&
                Map(id) is { } mapped)
            {
                reference.Id = mapped;
            }
            else
            {
                reference.Remove();
            }
        }
    }

    internal void Append(W.Body content)
    {
        var body = target.Body.Element;
        var isEmpty = body.ChildElements.All(_ => _ is W.SectionProperties);
        var existing = body.Descendants<W.SectionProperties>().ToList();
        var sections = content.Descendants<W.SectionProperties>().ToList();
        if (!isEmpty &&
            options.Start != SectionStart.Continuous)
        {
            RemoveAutomaticSpace(content);
        }

        if (existing.Count == 0 &&
            sections.Count == 0 &&
            (isEmpty || CanShareSection(body)))
        {
            if (!isEmpty &&
                options.Start == SectionStart.NewPage)
            {
                var start = SmallestParagraph();
                start.ParagraphProperties!.PageBreakBefore = new();
                body.AppendChild(start);
            }

            Move(content, body);
            return;
        }

        // The last section closes the body, where a document can leave it out. Every other one is in
        // the paragraph that ends it.
        if (content.LastChild is not W.SectionProperties)
        {
            sections.Add(content.AppendChild(WithSizeOf(existing.LastOrDefault())));
        }

        var last = body.LastChild as W.SectionProperties;
        last?.Remove();
        if (isEmpty)
        {
            existing.Clear();
        }
        else if (last == null)
        {
            last = WithSizeOf(sections[0]);
            existing.Add(last);
        }

        KeepGutters(existing, sections);
        KeepEvenPages(existing, sections);
        StopInheritance<W.HeaderReference>(sections[0], existing);
        StopInheritance<W.FooterReference>(sections[0], existing);
        KeepText(sections);
        KeepEndnotes(body, existing, content, sections);
        if (!isEmpty)
        {
            Start(sections[0]);
            EndSection(body, last!);
        }

        Move(content, body);
    }

    // Word leaves out the automatic space before the first paragraph of a document, but not before
    // that of a section.
    void RemoveAutomaticSpace(W.Body content)
    {
        if (content.Descendants().FirstOrDefault(_ => _ is W.Paragraph or W.Table) is not W.Paragraph paragraph ||
            !HasAutomaticSpace(paragraph.ParagraphProperties))
        {
            return;
        }

        var properties = paragraph.ParagraphProperties ??= new();
        var spacing = properties.SpacingBetweenLines ??= new();
        spacing.Before = "0";
        spacing.BeforeLines = 0;
        spacing.BeforeAutoSpacing = false;
    }

    bool HasAutomaticSpace(W.ParagraphProperties? properties)
    {
        if (properties?.SpacingBetweenLines?.BeforeAutoSpacing?.Value is { } stated)
        {
            return stated;
        }

        var root = target.Styles.Element;
        var styles = root
            .Elements<W.Style>()
            .Where(_ => (_.Type?.Value ?? W.StyleValues.Paragraph) == W.StyleValues.Paragraph)
            .ToList();
        var id = properties?.ParagraphStyleId?.Val?.Value;
        var style = id == null
            ? styles.LastOrDefault(_ => _.Default?.Value == true)
            : styles.FirstOrDefault(_ => _.StyleId?.Value == id);
        var visited = new HashSet<W.Style>();
        while (style != null &&
               visited.Add(style))
        {
            if (style.StyleParagraphProperties?.SpacingBetweenLines?.BeforeAutoSpacing?.Value is { } inherited)
            {
                return inherited;
            }

            id = style.BasedOn?.Val?.Value;
            style = styles.FirstOrDefault(_ => _.StyleId?.Value == id);
        }

        return root
            .DocDefaults?
            .ParagraphPropertiesDefault?
            .ParagraphPropertiesBaseStyle?
            .SpacingBetweenLines?
            .BeforeAutoSpacing?
            .Value == true;
    }

    static void Move(W.Body content, W.Body body)
    {
        foreach (var child in content.ChildElements.ToList())
        {
            child.Remove();
            body.AppendChild(child);
        }
    }

    // Without any section properties, Word uses the page size of the computer it runs on. That
    // can't be written down, so a document only keeps it when the content goes in the same section.
    bool CanShareSection(W.Body body) =>
        options is {RestartPageNumbers: false, Start: SectionStart.NewPage or SectionStart.Continuous} &&
        !body.Descendants<W.EndnoteReference>().Any();

    // For a document that doesn't say how large its pages are, the size of the other one is the best
    // guess. An empty w:sectPr would be US Letter.
    static W.SectionProperties WithSizeOf(W.SectionProperties? other)
    {
        var section = new W.SectionProperties();
        if (other?.GetFirstChild<W.PageSize>() is { } size)
        {
            section.AppendChild(size.CloneNode(true));
        }

        return section;
    }

    void Start(W.SectionProperties first)
    {
        SchemaOrder.Place(
            first,
            new W.SectionType
            {
                Val = options.Start.ToOpenXml()
            });

        // Numbers of lines that run through a document would otherwise count those before it too.
        if (first.GetFirstChild<W.LineNumberType>() is { } lines &&
            lines.Restart?.Value == W.LineNumberRestartValues.Continuous)
        {
            lines.Restart = W.LineNumberRestartValues.NewSection;
        }

        if (!options.RestartPageNumbers)
        {
            return;
        }

        var numbers = first.GetFirstChild<W.PageNumberType>();
        if (numbers == null)
        {
            numbers = new();
            SchemaOrder.Place(first, numbers);
        }

        numbers.Start ??= 1;
    }

    // The section has to end on a paragraph. Using the last one adds nothing to the page, where a new
    // one could be the line that doesn't fit on it.
    void EndSection(W.Body body, W.SectionProperties section)
    {
        var block = body.LastChild;
        // The ends of bookmarks and comments can come after it.
        while (block is OpenXmlLeafElement)
        {
            block = block.PreviousSibling();
        }

        // Endnotes come after the last paragraph, so the space after that one has to stay.
        if (block is not W.Paragraph paragraph ||
            paragraph.ParagraphProperties?.SectionProperties != null ||
            EndsWithEndnotes(body))
        {
            paragraph = SmallestParagraph();
            body.AppendChild(paragraph);
        }

        var properties = paragraph.ParagraphProperties ??= new();
        properties.SectionProperties = section;
        if (options.Start != SectionStart.Continuous)
        {
            RemoveSpaceAfter(properties);
        }
    }

    /// <summary>
    /// Turns off the space after a paragraph that ends a section.
    /// </summary>
    /// <remarks>
    /// It doesn't show at the end of a page. But Word takes it off the space before the next
    /// paragraph, also when that one is at the top of a new page.
    /// </remarks>
    internal static void RemoveSpaceAfter(W.ParagraphProperties properties)
    {
        var spacing = properties.SpacingBetweenLines ??= new();
        spacing.After = "0";
        spacing.AfterLines = 0;
        spacing.AfterAutoSpacing = false;
    }

    // Whether the last section, which isn't in the body at this point, has endnotes.
    static bool EndsWithEndnotes(W.Body body)
    {
        var result = false;
        foreach (var element in body.Descendants())
        {
            switch (element)
            {
                case W.EndnoteReference:
                    result = true;
                    break;
                case W.SectionProperties section when section.GetFirstChild<W.NoEndnote>() == null:
                    result = false;
                    break;
            }
        }

        return result;
    }

    /// <summary>
    /// A paragraph that can't be seen, for places that can't do without one.
    /// </summary>
    internal static W.Paragraph SmallestParagraph() =>
        new()
        {
            ParagraphProperties = new()
            {
                SpacingBetweenLines = new()
                {
                    Before = "0",
                    After = "0",
                    Line = "1",
                    LineRule = W.LineSpacingRuleValues.Exact
                },
                ParagraphMarkRunProperties = new(
                    new W.FontSize
                    {
                        Val = "2"
                    })
            }
        };

    // A header that several sections refer to is copied once.
    string? Map(string id)
    {
        if (!parts.TryGetValue(id, out var mapped))
        {
            mapped = Copy(id);
            parts.Add(id, mapped);
        }

        return mapped;
    }

    string? Copy(string id)
    {
        if (!source.TryGetPartById(id, out var part))
        {
            return null;
        }

        var main = target.MainPart;
        switch (part)
        {
            case HeaderPart { Header: { } header }:
            {
                var copy = main.AddNewPart<HeaderPart>();
                var root = (W.Header) header.CloneNode(true);
                rewrite(root, part, copy);
                copy.Header = root;
                return main.GetIdOfPart(copy);
            }
            case FooterPart { Footer: { } footer }:
            {
                var copy = main.AddNewPart<FooterPart>();
                var root = (W.Footer) footer.CloneNode(true);
                rewrite(root, part, copy);
                copy.Footer = root;
                return main.GetIdOfPart(copy);
            }
            default:
                return null;
        }
    }

    enum Edge
    {
        Left,
        Top,
        Right,
        Bottom
    }

    // The edge with the room for binding depends on the orientation of the first section in the
    // document, and on a setting. Where it would move, the room becomes part of the margin.
    void KeepGutters(List<W.SectionProperties> existing, List<W.SectionProperties> sections)
    {
        var first = existing.FirstOrDefault() ?? sections[0];
        foreach (var section in sections)
        {
            if (section.GetFirstChild<W.PageMargin>() is not { Gutter.Value: > 0 } margins)
            {
                continue;
            }

            var edge = GutterOf(section, sections[0], source);
            if (edge == GutterOf(section, first, target.MainPart))
            {
                continue;
            }

            var gutter = margins.Gutter.Value;
            margins.Gutter = 0;
            switch (edge)
            {
                case Edge.Left:
                    margins.Left = (margins.Left?.Value ?? 0) + gutter;
                    break;
                case Edge.Right:
                    margins.Right = (margins.Right?.Value ?? 0) + gutter;
                    break;
                case Edge.Top:
                    margins.Top = Widen(margins.Top?.Value ?? 0, gutter);
                    break;
                default:
                    margins.Bottom = Widen(margins.Bottom?.Value ?? 0, gutter);
                    break;
            }
        }
    }

    // A negative margin is one that a header can't make larger.
    static int Widen(int margin, uint gutter) =>
        margin < 0 ? margin - (int) gutter : margin + (int) gutter;

    static Edge GutterOf(W.SectionProperties section, W.SectionProperties first, MainDocumentPart main)
    {
        var isAtTop = IsOn(main.DocumentSettingsPart?.Settings?.GetFirstChild<W.GutterAtTop>());
        if (IsLandscape(section) != IsLandscape(first))
        {
            if (isAtTop)
            {
                return Edge.Left;
            }

            return IsLandscape(first) ? Edge.Bottom : Edge.Top;
        }

        if (isAtTop)
        {
            return Edge.Top;
        }

        return IsOn(section.GetFirstChild<W.GutterOnRight>()) ? Edge.Right : Edge.Left;
    }

    static bool IsLandscape(W.SectionProperties section) =>
        section.GetFirstChild<W.PageSize>()?.Orient?.Value == W.PageOrientationValues.Landscape;

    static bool IsOn(W.OnOffType? setting) =>
        setting != null &&
        setting.Val?.Value != false;

    // Whether even pages have headers of their own is set once per document. In the one where it was
    // off, they have the same header as the others, so they get a reference to that one.
    void KeepEvenPages(List<W.SectionProperties> existing, List<W.SectionProperties> sections)
    {
        var hadEvenPages = HasEvenAndOddHeaders(target.MainPart);
        var hasEvenPages = HasEvenAndOddHeaders(source);
        if (hasEvenPages && !hadEvenPages)
        {
            target.EnableEvenAndOddHeaders();
            existing.ForEach(UseDefaultOnEvenPages);
        }

        if (hadEvenPages && !hasEvenPages)
        {
            sections.ForEach(UseDefaultOnEvenPages);
        }
    }

    static bool HasEvenAndOddHeaders(MainDocumentPart main) =>
        IsOn(main.DocumentSettingsPart?.Settings?.GetFirstChild<W.EvenAndOddHeaders>());

    static void UseDefaultOnEvenPages(W.SectionProperties section)
    {
        UseDefaultOnEvenPages<W.HeaderReference>(section);
        UseDefaultOnEvenPages<W.FooterReference>(section);
    }

    static void UseDefaultOnEvenPages<T>(W.SectionProperties section)
        where T : W.HeaderFooterReferenceType, new()
    {
        Find<T>(section, W.HeaderFooterValues.Even)?.Remove();
        if (Find<T>(section, W.HeaderFooterValues.Default)?.Id?.Value is { } id)
        {
            Add<T>(section, W.HeaderFooterValues.Even, id);
        }
    }

    static T? Find<T>(W.SectionProperties section, W.HeaderFooterValues type)
        where T : W.HeaderFooterReferenceType =>
        section
            .Elements<T>()
            .FirstOrDefault(_ => TypeOf(_) == type);

    static W.HeaderFooterValues TypeOf(W.HeaderFooterReferenceType reference) =>
        reference.Type?.Value ?? W.HeaderFooterValues.Default;

    static void Add<T>(W.SectionProperties section, W.HeaderFooterValues type, string id)
        where T : W.HeaderFooterReferenceType, new() =>
        SchemaOrder.Add(
            section,
            new T
            {
                Type = type,
                Id = id
            });

    static readonly W.HeaderFooterValues[] types =
    [
        W.HeaderFooterValues.Default,
        W.HeaderFooterValues.First,
        W.HeaderFooterValues.Even
    ];

    // A section without a header has the one of the section before it. In its own document there was
    // none before the first one.
    void StopInheritance<T>(W.SectionProperties first, List<W.SectionProperties> existing)
        where T : W.HeaderFooterReferenceType, new()
    {
        string? blank = null;
        foreach (var type in types)
        {
            if (Find<T>(first, type) != null ||
                existing.All(_ => Find<T>(_, type) == null))
            {
                continue;
            }

            blank ??= AddBlank<T>();
            Add<T>(first, type, blank);
        }
    }

    string AddBlank<T>()
    {
        var main = target.MainPart;
        string id;
        if (typeof(T) == typeof(W.HeaderReference))
        {
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new(SmallestParagraph());
            id = main.GetIdOfPart(header);
        }
        else
        {
            var footer = main.AddNewPart<FooterPart>();
            footer.Footer = new(SmallestParagraph());
            id = main.GetIdOfPart(footer);
        }

        blankParts.Add(id);
        return id;
    }

    // A header moves the text down when it reaches below the margin. That goes for a blank one too,
    // and its distance from the edge of the page can be larger than the margin.
    void KeepText(List<W.SectionProperties> sections)
    {
        var headers = new Dictionary<W.HeaderFooterValues, string?>();
        var footers = new Dictionary<W.HeaderFooterValues, string?>();
        foreach (var section in sections)
        {
            foreach (var reference in section.Elements<W.HeaderFooterReferenceType>())
            {
                var inherited = reference is W.HeaderReference ? headers : footers;
                inherited[TypeOf(reference)] = reference.Id?.Value;
            }

            if (section.GetFirstChild<W.PageMargin>() is not { } margins)
            {
                continue;
            }

            if (AreBlank(headers) &&
                margins.Header?.Value >= margins.Top?.Value)
            {
                margins.Header = 0;
            }

            if (AreBlank(footers) &&
                margins.Footer?.Value >= margins.Bottom?.Value)
            {
                margins.Footer = 0;
            }
        }
    }

    bool AreBlank(Dictionary<W.HeaderFooterValues, string?> references) =>
        references.Count > 0 &&
        references.Values.All(_ => _ != null && blankParts.Contains(_));

    // Endnotes are at the end of the whole document, unless it is set to have them after each
    // section. With that setting, a section can leave its notes to the one after it. So the last
    // section of each document gets the notes of all of them.
    void KeepEndnotes(W.Body body, List<W.SectionProperties> existing, W.Body content, List<W.SectionProperties> sections)
    {
        var hadEndnotes = body.Descendants<W.EndnoteReference>().Any();
        var hadAfterSections = HasEndnotesAfterSections(target.MainPart);
        var hasAfterSections = HasEndnotesAfterSections(source);
        if (!hadEndnotes &&
            (!content.Descendants<W.EndnoteReference>().Any() || hadAfterSections == hasAfterSections))
        {
            return;
        }

        if (!hadAfterSections)
        {
            LeaveEndnotesToLast(existing);
            var settings = target.RequireSettings();
            var properties = settings.GetFirstChild<W.EndnoteDocumentWideProperties>();
            if (properties == null)
            {
                properties = new();
                SchemaOrder.Place(settings, properties);
            }

            SchemaOrder.Place(
                properties,
                new W.EndnotePosition
                {
                    Val = W.EndnotePositionValues.SectionEnd
                });
        }

        if (!hasAfterSections)
        {
            LeaveEndnotesToLast(sections);
        }
    }

    static bool HasEndnotesAfterSections(MainDocumentPart main) =>
        main.DocumentSettingsPart?
            .Settings?
            .GetFirstChild<W.EndnoteDocumentWideProperties>()?
            .GetFirstChild<W.EndnotePosition>()?
            .Val?
            .Value == W.EndnotePositionValues.SectionEnd;

    static void LeaveEndnotesToLast(List<W.SectionProperties> sections)
    {
        for (var index = 0; index < sections.Count; index++)
        {
            if (index == sections.Count - 1)
            {
                sections[index].RemoveAllChildren<W.NoEndnote>();
            }
            else
            {
                SchemaOrder.Place(sections[index], new W.NoEndnote());
            }
        }
    }
}
