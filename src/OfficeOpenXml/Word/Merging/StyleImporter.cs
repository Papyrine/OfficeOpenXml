using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Adds the styles that appended content uses to the document it goes to, and says which style
/// there stands for each.
/// </summary>
/// <remarks>
/// Styles are matched by name, as Word does. Ids can be anything, and depend on the language of the
/// Word that wrote the document.
/// <para>
/// A style that is the same in both documents is used as it is. A different one gets the first free
/// name of the form <c>heading 1 (2)</c>, unless the style with such a name is the same. That is
/// what stops a second document with the same template from adding the styles again.
/// </para>
/// </remarks>
sealed class StyleImporter
{
    const string normalTable = "Normal Table";

    readonly Document target;
    readonly bool keepLook;
    readonly ThemeFlattener flattener;
    readonly DefaultsDifference defaults;
    readonly ListImporter lists;
    readonly HashSet<string> danglingIds;

    readonly Dictionary<string, W.Style> sourceStyles = new(StringComparer.Ordinal);
    readonly W.Style sourceParagraph;
    readonly W.Style sourceTable;
    readonly W.Style impliedTable;
    readonly W.Style? sourceCharacter;

    readonly Dictionary<string, W.Style> targetStyles = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, W.Style> targetNames = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<W.Style, string> targetDescriptions = [];
    readonly W.Style? targetParagraph;
    readonly W.Style? targetTable;
    readonly W.Style? targetCharacter;

    readonly Dictionary<(W.Style Style, bool Bare), string?> mapped = [];
    readonly Dictionary<W.Style, StyledList?> sourceLists = [];
    readonly List<(W.Style Copy, W.Style Source, bool Bare)> added = [];

    internal StyleImporter(
        Document target,
        MainDocumentPart source,
        bool keepLook,
        ThemeFlattener flattener,
        DefaultsDifference defaults,
        ListImporter lists,
        HashSet<string> danglingIds)
    {
        this.target = target;
        this.keepLook = keepLook;
        this.flattener = flattener;
        this.defaults = defaults;
        this.lists = lists;
        this.danglingIds = danglingIds;

        var styles = source.StyleDefinitionsPart?.Styles?.Elements<W.Style>().ToList() ?? [];
        foreach (var style in styles)
        {
            if (style.StyleId?.Value is { } id &&
                !sourceStyles.ContainsKey(id))
            {
                sourceStyles.Add(id, style);
            }
        }

        sourceParagraph = Default(styles, W.StyleValues.Paragraph, "Normal") ?? Implied(W.StyleValues.Paragraph, "Normal");
        // Word only takes Normal Table for the default one when it is marked as that.
        impliedTable = ImpliedTable();
        sourceTable = Default(styles, W.StyleValues.Table) ?? impliedTable;
        sourceCharacter = Default(styles, W.StyleValues.Character, "Default Paragraph Font");

        // Word gives a document without a Normal style an empty one. It has to be there before
        // others are added, because styles are based on it.
        var existing = target.Styles.Element.Elements<W.Style>().ToList();
        if (Default(existing, W.StyleValues.Paragraph, "Normal") == null)
        {
            target.Styles.EnsureBuiltIn(BuiltInStyle.Normal);
            existing = target.Styles.Element.Elements<W.Style>().ToList();
        }

        foreach (var style in existing)
        {
            AddTarget(style);
        }

        targetParagraph = Default(existing, W.StyleValues.Paragraph, "Normal");
        targetTable = Default(existing, W.StyleValues.Table);
        targetCharacter = Default(existing, W.StyleValues.Character, "Default Paragraph Font");
    }

    static W.Style? Default(List<W.Style> styles, W.StyleValues type) =>
        styles.LastOrDefault(_ => TypeOf(_) == type && _.Default?.Value == true);

    internal static W.Style? Default(List<W.Style> styles, W.StyleValues type, string name) =>
        Default(styles, type) ??
        styles.LastOrDefault(_ => TypeOf(_) == type && NameOf(_) == name);

    static W.Style Implied(W.StyleValues type, string name) =>
        new()
        {
            Type = type,
            StyleId = IdFor(name),
            StyleName = new()
            {
                Val = name
            }
        };

    // The name without its spaces, which is how Word makes them.
    static string IdFor(string name) =>
        string.Concat(name.Split(' '));

    // A table without a style, in a document without a default one, has half a point of padding at
    // the sides. Normal Table, which is what Word adds to a document, has 5.4pt.
    static W.Style ImpliedTable()
    {
        var style = Implied(W.StyleValues.Table, normalTable);
        style.StyleTableProperties = new()
        {
            TableCellMarginDefault = new()
            {
                StartMargin = new()
                {
                    Width = "10",
                    Type = W.TableWidthUnitValues.Dxa
                },
                EndMargin = new()
                {
                    Width = "10",
                    Type = W.TableWidthUnitValues.Dxa
                }
            }
        };
        return style;
    }

    // Word has its own Normal Table, and ignores what a document says about it.
    static bool IsNormalTable(W.Style style) =>
        TypeOf(style) == W.StyleValues.Table &&
        string.Equals(NameOf(style), normalTable, StringComparison.OrdinalIgnoreCase);

    // What a style looks like, in a form that can be compared and added.
    W.Style Effective(W.Style style, ListReader reader, bool bare)
    {
        if (IsNormalTable(style) &&
            style != impliedTable)
        {
            return BuiltInStyleDefinitions.Build(BuiltInStyle.TableNormal);
        }

        var copy = (W.Style) style.CloneNode(true);
        UseStartAndEnd(copy);

        // A level of a list only numbers one style, so the second copy of this one can't have it.
        // Its paragraphs get the list themselves.
        if (copy.StyleParagraphProperties is {NumberingProperties: not null} properties &&
            (bare || !reader.IsNumbered(style)))
        {
            properties.NumberingProperties = new()
            {
                NumberingId = new()
                {
                    Val = 0
                }
            };
        }

        return copy;
    }

    // Both forms mean the same, but Word ignores the w:left and w:right of a table style when one
    // before it has w:start. A style with w:start works after either.
    static void UseStartAndEnd(W.Style style)
    {
        foreach (var margins in style.Descendants<W.TableCellMarginDefault>().ToList())
        {
            if (margins.TableCellLeftMargin is { } left)
            {
                margins.TableCellLeftMargin = null;
                margins.StartMargin ??= new()
                {
                    Width = left.Width?.InnerText,
                    Type = UnitOf(left.Type)
                };
            }

            if (margins.TableCellRightMargin is { } right)
            {
                margins.TableCellRightMargin = null;
                margins.EndMargin ??= new()
                {
                    Width = right.Width?.InnerText,
                    Type = UnitOf(right.Type)
                };
            }
        }
    }

    static W.TableWidthUnitValues UnitOf(EnumValue<W.TableWidthValues>? type) =>
        type?.Value == W.TableWidthValues.Nil ? W.TableWidthUnitValues.Nil : W.TableWidthUnitValues.Dxa;

    void AddTarget(W.Style style)
    {
        if (style.StyleId?.Value is { } id)
        {
            targetStyles[id] = style;
        }

        targetNames[NameOf(style)] = style;
    }

    static W.StyleValues TypeOf(W.Style style) =>
        style.Type?.Value ?? W.StyleValues.Paragraph;

    static string NameOf(W.Style style) =>
        style.StyleName?.Val?.Value ?? style.StyleId?.Value ?? "";

    /// <summary>
    /// Whether anything was added to the styles part.
    /// </summary>
    internal bool Any => added.Count > 0;

    /// <summary>
    /// Gives a copied paragraph its style in the target.
    /// </summary>
    internal void Apply(W.Paragraph paragraph)
    {
        var properties = paragraph.ParagraphProperties;
        var stated = properties?.ParagraphStyleId?.Val?.Value;
        // Word shows a paragraph with a style that isn't defined in the default one. The target can
        // define it, so the id can't stay.
        var style = Find(stated, W.StyleValues.Paragraph);
        var id = Map(style ?? sourceParagraph, defaults.Any && IsInTable(paragraph));
        if (id == null ||
            (style == null && id == targetParagraph?.StyleId?.Value))
        {
            if (stated != null)
            {
                properties!.ParagraphStyleId = null;
            }
        }
        else
        {
            properties ??= paragraph.ParagraphProperties = new();
            properties.ParagraphStyleId = new()
            {
                Val = id
            };
        }

        if (keepLook)
        {
            ApplyList(paragraph, style ?? sourceParagraph, id);
        }
    }

    /// <summary>
    /// Gives a copied table its style in the target.
    /// </summary>
    internal void Apply(W.Table table)
    {
        var properties = table.GetFirstChild<W.TableProperties>();
        var stated = properties?.TableStyle?.Val?.Value;
        var style = Find(stated, W.StyleValues.Table);
        // With the styles of the target, a table without one gets its default.
        var id = style == null && !keepLook ? null : Map(style ?? sourceTable, false);
        if (id == null ||
            (style == null && id == targetTable?.StyleId?.Value))
        {
            if (stated != null)
            {
                properties!.TableStyle = null;
            }

            return;
        }

        if (properties == null)
        {
            properties = new();
            table.PrependChild(properties);
        }

        properties.TableStyle = new()
        {
            Val = id
        };
    }

    /// <summary>
    /// The style to name for one that isn't the style of a paragraph or table itself: the style of a
    /// run, or one that a tracked change remembers. Null for none.
    /// </summary>
    internal string? Map(string? id, W.StyleValues type)
    {
        if (Find(id, type) is not { } style ||
            style == sourceCharacter)
        {
            return null;
        }

        return Map(style, false);
    }

    W.Style? Find(string? id, W.StyleValues type)
    {
        if (id != null &&
            sourceStyles.TryGetValue(id, out var style) &&
            TypeOf(style) == type)
        {
            return style;
        }

        return null;
    }

    static bool IsInTable(OpenXmlElement element)
    {
        for (var parent = element.Parent; parent != null; parent = parent.Parent)
        {
            switch (parent)
            {
                case W.TableCell:
                    return true;
                case W.TextBoxContent:
                    return false;
            }
        }

        return false;
    }

    /// <summary>
    /// The style in the target for one of the source.
    /// </summary>
    /// <param name="style">The style of the source.</param>
    /// <param name="bare">
    /// Whether to leave the differences between the defaults of the documents out. A paragraph in a
    /// table gets such a style. What its style states counts for more than what the style of the
    /// table does, where the defaults count for less. So the style of the table has them instead.
    /// </param>
    string? Map(W.Style style, bool bare)
    {
        var key = (style, bare && TypeOf(style) == W.StyleValues.Paragraph);
        if (mapped.TryGetValue(key, out var id))
        {
            return id;
        }

        // For a style that is based on itself through others.
        mapped[key] = null;
        id = keepLook ? Match(style, key.Item2) : UseExisting(style);
        mapped[key] = id;
        return id;
    }

    string? UseExisting(W.Style style)
    {
        if (style == sourceParagraph)
        {
            return targetParagraph?.StyleId?.Value;
        }

        if (targetNames.TryGetValue(NameOf(style), out var existing) &&
            TypeOf(existing) == TypeOf(style))
        {
            return existing.StyleId?.Value;
        }

        return Add(Copy(style, false), style, false);
    }

    string? Match(W.Style style, bool bare)
    {
        if (style == impliedTable &&
            targetTable == null &&
            !defaults.Any)
        {
            return null;
        }

        var copy = Copy(style, bare);
        var name = NameOf(style);
        var description = Describe(copy, lists.Source, flattener);
        for (var number = 1;; number++)
        {
            var candidate = number == 1 ? name : Numbered(name, number);
            if (!targetNames.TryGetValue(candidate, out var existing))
            {
                // Word wouldn't look at what a style with this name states. It would also become the
                // default for the tables that were there already, once Word saves the document.
                if (candidate == normalTable)
                {
                    continue;
                }

                return Add(copy, style, bare, number);
            }

            if (TypeOf(existing) == TypeOf(style) &&
                DescribeTarget(existing) == description)
            {
                return existing.StyleId?.Value;
            }
        }
    }

    static string Numbered(string name, int number) =>
        $"{name} ({number.ToString(CultureInfo.InvariantCulture)})";

    // A copy that refers to the styles of the target, and states what it got from the source.
    W.Style Copy(W.Style style, bool bare)
    {
        var copy = Effective(style, lists.Source, bare);
        flattener.Apply(copy);

        var type = TypeOf(style);
        var parent = Find(style.BasedOn?.Val?.Value, type);
        if (parent == style ||
            parent == sourceCharacter)
        {
            parent = null;
        }

        var parentId = parent == null ? null : Map(parent, bare);
        copy.BasedOn = parentId == null
            ? null
            : new()
            {
                Val = parentId
            };

        if (keepLook &&
            copy.BasedOn == null &&
            !bare &&
            (type == W.StyleValues.Paragraph || type == W.StyleValues.Table))
        {
            defaults.WriteInto(copy);
        }

        return copy;
    }

    string DescribeTarget(W.Style style)
    {
        if (!targetDescriptions.TryGetValue(style, out var description))
        {
            description = Describe(Effective(style, lists.Target, false), lists.Target, null);
            targetDescriptions[style] = description;
        }

        return description;
    }

    // Everything about a style that shows in a document, as text. What is left out is how Word lists
    // it, and what it is called.
    string Describe(W.Style style, ListReader reader, ThemeFlattener? flattener)
    {
        var copy = (W.Style) style.CloneNode(true);
        copy.StyleId = null;
        copy.Default = null;
        copy.CustomStyle = null;
        copy.Type = TypeOf(style);
        foreach (var child in copy.ChildElements.ToList())
        {
            if (child is not (
                W.BasedOn or
                W.StyleParagraphProperties or
                W.StyleRunProperties or
                W.StyleTableProperties or
                W.TableStyleConditionalFormattingTableRowProperties or
                W.StyleTableCellProperties or
                W.TableStyleProperties))
            {
                child.Remove();
            }
        }

        // Being based on the default character style is the same as not being based on any. The
        // style of the source is compared after its parent was mapped, so this is always an id of
        // the target.
        if (copy.BasedOn?.Val?.Value is { } basedOn &&
            basedOn == targetCharacter?.StyleId?.Value)
        {
            copy.BasedOn = null;
        }

        StateOutlineLevel(copy, NameOf(style));

        var list = "";
        if (copy.StyleParagraphProperties is { } properties)
        {
            properties.ParagraphPropertiesChange = null;
            if (properties.NumberingProperties is { NumberingId.Val.Value: { } id } numbering)
            {
                var level = numbering.NumberingLevelReference?.Val?.Value ?? 0;
                list = level.ToString(CultureInfo.InvariantCulture) + reader.Describe(id, flattener);
                properties.NumberingProperties = null;
            }

            if (!properties.HasChildren)
            {
                copy.StyleParagraphProperties = null;
            }
        }

        if (copy.StyleRunProperties is { HasChildren: false })
        {
            copy.StyleRunProperties = null;
        }

        return copy.OuterXml + list;
    }

    // Word knows the level of its heading styles by their names, so a copy with another name has to
    // state it. Tables of contents and the navigation pane use it.
    static void StateOutlineLevel(W.Style style, string name)
    {
        if (HeadingLevel(name) is not { } level)
        {
            return;
        }

        var properties = style.StyleParagraphProperties ??= new();
        properties.OutlineLevel ??= new()
        {
            Val = level - 1
        };
    }

    internal static int? HeadingLevel(string? name)
    {
        if (name?.Length == 9 &&
            name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) &&
            name[8] is >= '1' and <= '9')
        {
            return name[8] - '0';
        }

        return null;
    }

    string Add(W.Style copy, W.Style style, bool bare, int number = 1)
    {
        var name = NameOf(style);
        // The name can be that of a style of another kind.
        while (targetNames.ContainsKey(number == 1 ? name : Numbered(name, number)))
        {
            number++;
        }

        var id = UniqueId(style.StyleId?.Value ?? IdFor(name), number);
        copy.StyleId = id;
        copy.Type = TypeOf(style);
        copy.Default = null;
        copy.Aliases = null;
        copy.Rsid = null;
        copy.LinkedStyle = null;
        copy.NextParagraphStyle = null;
        if (number > 1)
        {
            StateOutlineLevel(copy, name);
            name = Numbered(name, number);
            copy.CustomStyle = true;
        }

        copy.StyleName = new()
        {
            Val = name
        };

        if (copy.StyleParagraphProperties?.NumberingProperties?.NumberingId is { Val.Value: var listId } list)
        {
            list.Val = lists.Map(listId);
        }

        target.Styles.Element.AppendChild(copy);
        AddTarget(copy);
        added.Add((copy, style, bare));

        // A paragraph style and the character style with the same look belong together.
        if (style.LinkedStyle?.Val?.Value is { } linkedId &&
            sourceStyles.TryGetValue(linkedId, out var linked))
        {
            Map(linked, false);
        }

        return id;
    }

    string UniqueId(string id, int number)
    {
        var unique = number == 1 ? id : Suffixed(id, number);
        // An id that the target uses without a style for it counts too. Its content would get this
        // style.
        while (targetStyles.ContainsKey(unique) ||
               danglingIds.Contains(unique))
        {
            number++;
            unique = Suffixed(id, number);
        }

        return unique;
    }

    static string Suffixed(string id, int number) =>
        id + "_" + number.ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// Links the added styles to each other, and the levels of the added lists to them.
    /// </summary>
    internal void Finish()
    {
        foreach (var (copy, style, bare) in added)
        {
            if (Find(style.NextParagraphStyle?.Val?.Value, W.StyleValues.Paragraph) is { } next &&
                next != style)
            {
                var id = MappedId(next, bare);
                if (id == null &&
                    targetNames.TryGetValue(NameOf(next), out var existing) &&
                    TypeOf(existing) == W.StyleValues.Paragraph)
                {
                    id = existing.StyleId?.Value;
                }

                if (id != null)
                {
                    copy.NextParagraphStyle = new()
                    {
                        Val = id
                    };
                }
            }

            if (Partner(style) is { } partner &&
                AddedFor(partner) is { } partnerCopy &&
                AddedFor(style) == copy)
            {
                copy.LinkedStyle = new()
                {
                    Val = partnerCopy.StyleId
                };
            }
        }

        lists.LinkStyles(_ => sourceStyles.TryGetValue(_, out var style) ? AddedFor(style)?.StyleId?.Value : null);
    }

    // The style that is linked to this one, when that one is linked to this one as well.
    W.Style? Partner(W.Style style)
    {
        if (style.LinkedStyle?.Val?.Value is { } id &&
            sourceStyles.TryGetValue(id, out var linked) &&
            linked.LinkedStyle?.Val?.Value == style.StyleId?.Value)
        {
            return linked;
        }

        return null;
    }

    string? MappedId(W.Style style, bool bare)
    {
        if (mapped.TryGetValue((style, bare), out var id) ||
            mapped.TryGetValue((style, !bare), out id))
        {
            return id;
        }

        return null;
    }

    W.Style? AddedFor(W.Style style) =>
        added
            .Where(_ => _.Source == style)
            .OrderBy(_ => _.Bare)
            .Select(_ => _.Copy)
            .FirstOrDefault();

    /// <summary>
    /// The name that a style of the source has in the target, or null when it isn't used there or
    /// has the same one.
    /// </summary>
    internal string? NewName(string name)
    {
        var style = sourceStyles.Values.FirstOrDefault(_ => string.Equals(NameOf(_), name, StringComparison.OrdinalIgnoreCase));
        if (style == null ||
            MappedId(style, false) is not { } id ||
            !targetStyles.TryGetValue(id, out var existing))
        {
            return null;
        }

        var result = NameOf(existing);
        return string.Equals(result, name, StringComparison.OrdinalIgnoreCase) ? null : result;
    }

    /// <summary>
    /// The list that a style puts its paragraphs in.
    /// </summary>
    sealed record StyledList(int Id, int Level, W.Indentation? Indentation);

    // Two documents with the same numbered headings share the style, and with it the list. Each
    // appended document has to start again at 1, so its paragraphs get their own list directly.
    void ApplyList(W.Paragraph paragraph, W.Style style, string? id)
    {
        var properties = paragraph.ParagraphProperties;
        if (properties?.NumberingProperties?.NumberingId != null ||
            ListOf(style) is not { } list)
        {
            return;
        }

        var listId = lists.Map(list.Id);
        if (listId == 0 ||
            TargetListOf(id ?? targetParagraph?.StyleId?.Value) == listId)
        {
            return;
        }

        properties ??= paragraph.ParagraphProperties = new();
        var numbering = properties.NumberingProperties ??= new();
        numbering.NumberingLevelReference ??= new()
        {
            Val = list.Level
        };
        numbering.NumberingId = new()
        {
            Val = listId
        };

        // The indent of a list that the paragraph names counts for more than that of its style,
        // where the style's counts for more than that of the style's list.
        if (list.Indentation != null)
        {
            var merged = new W.ParagraphProperties
            {
                Indentation = (W.Indentation) list.Indentation.CloneNode(true)
            };
            if (properties.Indentation is { } stated)
            {
                PropertiesOverlay.Apply(
                    merged,
                    new W.ParagraphProperties
                    {
                        Indentation = (W.Indentation) stated.CloneNode(true)
                    });
            }

            var indentation = merged.Indentation!;
            merged.Indentation = null;
            properties.Indentation = indentation;
        }
    }

    StyledList? ListOf(W.Style style)
    {
        if (!sourceLists.TryGetValue(style, out var list))
        {
            list = ReadList(style);
            sourceLists[style] = list;
        }

        return list;
    }

    StyledList? ReadList(W.Style style)
    {
        if (lists.Source.ListOf(style) is not { } list)
        {
            return null;
        }

        var indentations = new List<W.Indentation>();
        var isStated = false;
        var visited = new HashSet<W.Style>();
        for (var current = style; current != null && visited.Add(current); current = Find(current.BasedOn?.Val?.Value, W.StyleValues.Paragraph))
        {
            var properties = current.StyleParagraphProperties;
            if (properties?.Indentation is { } indentation)
            {
                indentations.Add(indentation);
            }

            if (properties?.NumberingProperties is not { } numbering)
            {
                continue;
            }

            // The one that says something about the list is the one that has to own its level.
            if (!isStated &&
                !lists.Source.IsNumbered(current))
            {
                return null;
            }

            isStated = true;
            if (numbering.NumberingId != null)
            {
                break;
            }
        }

        var merged = Merge(indentations);
        if (merged != null)
        {
            flattener.Apply(merged);
        }

        return new(list.Id, list.Level, merged);
    }

    // From the style itself to the one it is based on, so the first ones win.
    static W.Indentation? Merge(List<W.Indentation> indentations)
    {
        if (indentations.Count == 0)
        {
            return null;
        }

        var merged = new W.ParagraphProperties();
        for (var index = indentations.Count - 1; index >= 0; index--)
        {
            PropertiesOverlay.Apply(
                merged,
                new W.ParagraphProperties
                {
                    Indentation = (W.Indentation) indentations[index].CloneNode(true)
                });
        }

        var result = merged.Indentation;
        merged.Indentation = null;
        return result;
    }

    int? TargetListOf(string? id)
    {
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (id != null &&
               visited.Add(id) &&
               targetStyles.TryGetValue(id, out var style))
        {
            if (style.StyleParagraphProperties?.NumberingProperties?.NumberingId?.Val?.Value is { } listId)
            {
                return listId;
            }

            id = style.BasedOn?.Val?.Value;
        }

        return null;
    }
}
