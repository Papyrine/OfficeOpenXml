using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Adds the lists that appended content uses to the document it goes to.
/// </summary>
/// <remarks>
/// Each gets a definition of its own, also when the document has one that looks the same. Lists that
/// share a definition are one list to Word, and the appended one would continue its numbers.
/// </remarks>
sealed class ListImporter(
    Document target,
    MainDocumentPart source,
    ThemeFlattener flattener,
    PartCopier parts,
    ShapeImporter shapes)
{
    readonly Dictionary<int, int> instances = [];
    readonly Dictionary<W.AbstractNum, int> definitions = [];
    readonly Dictionary<int, int> pictures = [];
    readonly List<(W.Level Level, string StyleId)> styledLevels = [];
    HashSet<string>? usedNsids;

    internal ListReader Source { get; } = new(source);

    internal ListReader Target { get; } = new(target.MainPart);

    internal bool Any => instances.Count > 0;

    /// <summary>
    /// The id that a list of the source has in the target. Zero, which is no list, stays zero, and
    /// so is an id without a list, because the target can have one under it.
    /// </summary>
    internal int Map(int id)
    {
        if (id == 0)
        {
            return 0;
        }

        if (!instances.TryGetValue(id, out var mapped))
        {
            mapped = Copy(id);
            instances[id] = mapped;
        }

        return mapped;
    }

    int Copy(int id)
    {
        if (Source.Instance(id) is not { } instance ||
            Source.Definition(instance) is not { } definition)
        {
            return 0;
        }

        if (!definitions.TryGetValue(definition, out var definitionId))
        {
            definitionId = Copy(definition);
            definitions[definition] = definitionId;
        }

        var copy = (W.NumberingInstance) instance.CloneNode(true);
        copy.NumberID = target.Numbering.AllocateNumberingId();
        copy.DurableId = null;
        copy.AbstractNumId = new()
        {
            Val = definitionId
        };
        Adjust(copy);
        SchemaOrder.Add(target.Numbering.RequireRoot(), copy);
        return copy.NumberID.Value;
    }

    int Copy(W.AbstractNum definition)
    {
        var copy = (W.AbstractNum) definition.CloneNode(true);
        var id = target.Numbering.AllocateAbstractId();
        copy.AbstractNumberId = id;
        // The levels are here, so there is no need to look for them through a list style.
        copy.StyleLink = null;
        copy.NumberingStyleLink = null;
        if (copy.Nsid?.Val?.Value is { } nsid)
        {
            copy.Nsid.Val = UniqueNsid(nsid);
        }

        Adjust(copy);
        SchemaOrder.Add(target.Numbering.RequireRoot(), copy);
        return id;
    }

    void Adjust(OpenXmlCompositeElement copy)
    {
        flattener.Apply(copy);
        foreach (var level in copy.Descendants<W.Level>())
        {
            if (level.ParagraphStyleIdInLevel?.Val?.Value is { } styleId)
            {
                level.ParagraphStyleIdInLevel = null;
                styledLevels.Add((level, styleId));
            }

            if (level.LevelPictureBulletId?.Val?.Value is { } picture)
            {
                level.LevelPictureBulletId.Val = MapPicture(picture);
            }
        }
    }

    // Word takes two definitions with the same nsid for one list.
    string UniqueNsid(string nsid)
    {
        usedNsids ??=
        [
            with(StringComparer.OrdinalIgnoreCase),
            .. target.Numbering
                .RequireRoot()
                .Elements<W.AbstractNum>()
                .Select(_ => _.Nsid?.Val?.Value)
                .OfType<string>()
        ];

        while (!usedNsids.Add(nsid))
        {
            _ = uint.TryParse(nsid, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var number);
            nsid = unchecked(number + 1).ToString("X8", CultureInfo.InvariantCulture);
        }

        return nsid;
    }

    int MapPicture(int id)
    {
        if (pictures.TryGetValue(id, out var mapped))
        {
            return mapped;
        }

        var picture = source
            .NumberingDefinitionsPart?
            .Numbering?
            .Elements<W.NumberingPictureBullet>()
            .FirstOrDefault(_ => _.NumberingPictureBulletId?.Value == id);
        var root = target.Numbering.RequireRoot();
        mapped = root
            .Elements<W.NumberingPictureBullet>()
            .Select(_ => _.NumberingPictureBulletId?.Value ?? 0)
            .DefaultIfEmpty(-1)
            .Max() + 1;
        pictures[id] = mapped;
        if (picture == null)
        {
            return mapped;
        }

        var copy = (W.NumberingPictureBullet) picture.CloneNode(true);
        copy.NumberingPictureBulletId = mapped;
        foreach (var element in copy.Descendants().ToList())
        {
            parts.Apply(element, source.NumberingDefinitionsPart!, target.MainPart.NumberingDefinitionsPart!);
            shapes.Apply(element, target.MainPart.NumberingDefinitionsPart!);
        }

        shapes.Follow(copy);

        SchemaOrder.Add(root, copy);
        return mapped;
    }

    /// <summary>
    /// Links the levels to the styles that were added for them. A level of a style that the target
    /// had already stays without one, because the style belongs to another list there.
    /// </summary>
    internal void LinkStyles(Func<string, string?> addedStyle)
    {
        foreach (var (level, styleId) in styledLevels)
        {
            if (addedStyle(styleId) is { } id)
            {
                level.ParagraphStyleIdInLevel = new()
                {
                    Val = id
                };
            }
        }
    }
}
