using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Looks up the list definitions of a document, and describes them in a way that can be compared
/// with those of another.
/// </summary>
sealed class ListReader(MainDocumentPart main)
{
    W.Numbering? Root => main.NumberingDefinitionsPart?.Numbering;

    internal W.NumberingInstance? Instance(int id) =>
        Root?
            .Elements<W.NumberingInstance>()
            .FirstOrDefault(_ => _.NumberID?.Value == id);

    /// <summary>
    /// The definition that has the levels of a list.
    /// </summary>
    /// <remarks>
    /// A definition can leave its levels to a list style: it names the style, the style names a
    /// list, and the definition of that list has them.
    /// </remarks>
    internal W.AbstractNum? Definition(W.NumberingInstance instance)
    {
        var definition = Abstract(instance);
        if (definition?.NumberingStyleLink?.Val?.Value is not { } styleId)
        {
            return definition;
        }

        var style = main
            .StyleDefinitionsPart?
            .Styles?
            .Elements<W.Style>()
            .FirstOrDefault(_ => _.StyleId?.Value == styleId);
        if (style?.StyleParagraphProperties?.NumberingProperties?.NumberingId?.Val?.Value is { } id &&
            Instance(id) is { } linked &&
            Abstract(linked) is { } linkedDefinition)
        {
            return linkedDefinition;
        }

        return definition;
    }

    W.AbstractNum? Abstract(W.NumberingInstance instance)
    {
        var id = instance.AbstractNumId?.Val?.Value;
        return Root?
            .Elements<W.AbstractNum>()
            .FirstOrDefault(_ => _.AbstractNumberId?.Value == id);
    }

    readonly Dictionary<(W.AbstractNum Definition, int Level), W.Style?> owners = [];

    /// <summary>
    /// Whether a style that states a list numbers its paragraphs.
    /// </summary>
    /// <remarks>
    /// To Word, a level of a list belongs to one style. It is the one that the level names, when that
    /// style is in the list. Otherwise it is the first one, where headings come before the others.
    /// Paragraphs of another style with the same level have no number.
    /// </remarks>
    internal bool IsNumbered(W.Style style)
    {
        if (ListOf(style) is not { } list ||
            Instance(list.Id) is not { } instance ||
            Definition(instance) is not { } definition)
        {
            return false;
        }

        var key = (definition, list.Level);
        if (!owners.TryGetValue(key, out var owner))
        {
            owner = FindOwner(definition, list.Level);
            owners.Add(key, owner);
        }

        return owner == null || owner.StyleId?.Value == style.StyleId?.Value;
    }

    W.Style? FindOwner(W.AbstractNum definition, int level)
    {
        var styles = Styles
            .Where(_ =>
                (_.Type == null || _.Type.Value == W.StyleValues.Paragraph) &&
                _.StyleParagraphProperties?.NumberingProperties != null &&
                ListOf(_) is { } list &&
                list.Level == level &&
                Instance(list.Id) is { } instance &&
                Definition(instance) == definition)
            .ToList();
        var named = definition
            .Elements<W.Level>()
            .FirstOrDefault(_ => _.LevelIndex?.Value == level)?
            .ParagraphStyleIdInLevel?
            .Val?
            .Value;
        return styles.FirstOrDefault(_ => _.StyleId?.Value == named) ??
               styles
                   .OrderBy(_ => StyleImporter.HeadingLevel(_.StyleName?.Val?.Value) ?? int.MaxValue)
                   .FirstOrDefault();
    }

    IEnumerable<W.Style> Styles =>
        main.StyleDefinitionsPart?.Styles?.Elements<W.Style>() ?? [];

    /// <summary>
    /// The list and level that a style states, or has from the styles it is based on. Null for none.
    /// </summary>
    internal (int Id, int Level)? ListOf(W.Style style)
    {
        int? level = null;
        var visited = new HashSet<W.Style>();
        for (var current = style; current != null && visited.Add(current); current = ParentOf(current))
        {
            var numbering = current.StyleParagraphProperties?.NumberingProperties;
            level ??= numbering?.NumberingLevelReference?.Val?.Value;
            if (numbering?.NumberingId?.Val?.Value is { } id)
            {
                return id == 0 ? null : (id, level ?? 0);
            }
        }

        return null;
    }

    W.Style? ParentOf(W.Style style) =>
        style.BasedOn?.Val?.Value is { } id ? Styles.FirstOrDefault(_ => _.StyleId?.Value == id) : null;

    /// <summary>
    /// What a list looks like. Two lists with the same description look the same.
    /// </summary>
    /// <param name="id">The id of the list.</param>
    /// <param name="flattener">
    /// What is applied to the lists of the appended document, or null for those of the existing one.
    /// </param>
    internal string Describe(int id, ThemeFlattener? flattener)
    {
        if (Instance(id) is not { } instance ||
            Definition(instance) is not { } definition)
        {
            return "";
        }

        var builder = new StringBuilder();
        foreach (var element in definition.ChildElements.Concat(instance.ChildElements))
        {
            if (element is not (W.Level or W.LevelOverride))
            {
                continue;
            }

            var copy = element.CloneNode(true);
            foreach (var level in copy.Descendants<W.Level>().Prepend(copy as W.Level))
            {
                if (level == null)
                {
                    continue;
                }

                level.ParagraphStyleIdInLevel = null;
                level.TemplateCode = null;
                level.Tentative = null;

                // The id says nothing about which picture it is, so lists with one in the two
                // documents are never the same.
                if (level.LevelPictureBulletId != null)
                {
                    builder.Append(flattener == null ? "existing" : "appended");
                }
            }

            flattener?.Apply(copy);
            builder.Append(copy.OuterXml);
        }

        return builder.ToString();
    }
}
