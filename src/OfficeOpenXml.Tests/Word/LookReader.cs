using A = OfficeOpenXml.Drawing;
using W = OfficeOpenXml.Wordprocessing;
using W14 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// Describes what the content of a document looks like, without the names and ids behind it, so that
/// two documents can be compared.
/// </summary>
/// <remarks>
/// This works out the formatting from the elements alone, the way Word does: document defaults,
/// table style, paragraph style, list, character style, and what is on the content itself. It shares
/// no code with the library, so a mistake there doesn't hide here.
/// </remarks>
sealed class LookReader
{
    readonly MainDocumentPart main;
    readonly Dictionary<string, W.Style> styles = [];
    readonly W.Style? paragraphDefault;
    readonly W.Style? tableDefault;
    readonly Dictionary<int, W.NumberingInstance> lists = [];
    readonly Dictionary<int, W.AbstractNum> definitions = [];
    readonly Dictionary<int, int[]> counters = [];
    readonly HashSet<int> started = [];
    readonly Dictionary<(W.AbstractNum Definition, int Depth), W.Style?> owners = [];
    readonly W.Settings? settings;
    readonly List<Section> sections;
    readonly OpenXmlElement? firstBlock;
    readonly double defaultSize;
    readonly double characterWidth;

    sealed record Section(W.SectionProperties? Properties, Dictionary<string, OpenXmlPart?> Parts);

    public LookReader(MainDocumentPart main)
    {
        this.main = main;
        settings = main.DocumentSettingsPart?.Settings;
        foreach (var style in main.StyleDefinitionsPart?.Styles?.Elements<W.Style>() ?? [])
        {
            styles.TryAdd(style.StyleId?.Value ?? "", style);
        }

        paragraphDefault = Default(W.StyleValues.Paragraph, "Normal");
        // Only one that is marked as the default counts, where Normal counts by its name too.
        tableDefault = Default(W.StyleValues.Table, null);

        var numbering = main.NumberingDefinitionsPart?.Numbering;
        foreach (var list in numbering?.Elements<W.NumberingInstance>() ?? [])
        {
            lists.TryAdd(list.NumberID?.Value ?? 0, list);
        }

        foreach (var definition in numbering?.Elements<W.AbstractNum>() ?? [])
        {
            definitions.TryAdd(definition.AbstractNumberId?.Value ?? 0, definition);
        }

        sections = ReadSections();
        firstBlock = Blocks(main.Document!.Body!).FirstOrDefault();

        defaultSize = DefaultSize();
        characterWidth = defaultSize + DefaultSpacing();
        var grid = sections.Last().Properties?.GetFirstChild<W.DocGrid>();
        if (grid?.Type?.InnerText is "linesAndChars" or "snapToChars")
        {
            characterWidth += (grid.CharacterSpace?.Value ?? 0) / 4096d;
        }
    }

    W.Style? Default(W.StyleValues type, string? name) =>
        styles.Values.LastOrDefault(_ => Type(_) == type && _.Default?.Value == true) ??
        styles.Values.LastOrDefault(_ => Type(_) == type && name != null && _.StyleName?.Val?.Value == name);

    static W.StyleValues Type(W.Style style) =>
        style.Type?.Value ?? W.StyleValues.Paragraph;

    public int SectionCount => sections.Count;

    /// <summary>
    /// The position in <see cref="Body"/> of the last paragraph that isn't inside another block, or
    /// -1 when there is none.
    /// </summary>
    public int LastParagraph =>
        Blocks(main.Document!.Body!).ToList().FindLastIndex(_ => _ is W.Paragraph {Parent: W.Body});

    /// <summary>
    /// One description for each paragraph and table of the body.
    /// </summary>
    public List<string> Body() =>
        [.. Blocks(main.Document!.Body!).Select(Describe)];

    static IEnumerable<OpenXmlElement> Blocks(OpenXmlElement root) =>
        root.Descendants().Where(_ => _ is W.Paragraph or W.Table);

    string Describe(OpenXmlElement block) =>
        block is W.Paragraph paragraph ? Describe(paragraph) : Describe((W.Table) block);

    /// <summary>
    /// One description for each section, with its headers and footers.
    /// </summary>
    public List<string> Sections() =>
        [.. sections.Select(Describe)];

    string Describe(Section section)
    {
        var builder = new StringBuilder();
        foreach (var kind in new[] {"header", "footer"})
        {
            foreach (var (type, part) in Shown(section, kind))
            {
                builder.AppendLine($"{type} {Story(part)}");
            }
        }

        return builder.ToString();
    }

    // What the first page, the even pages and the others have. The first two can be switched off.
    IEnumerable<(string Type, OpenXmlPart? Part)> Shown(Section section, string kind)
    {
        var evenAndOdd = settings?.GetFirstChild<W.EvenAndOddHeaders>() is { } setting && setting.Val?.Value != false;
        var hasFirst = section.Properties?.GetFirstChild<W.TitlePage>() is { } title && title.Val?.Value != false;
        yield return ("first", section.Parts[kind + (hasFirst ? "first" : "default")]);
        yield return ("even", section.Parts[kind + (evenAndOdd ? "even" : "default")]);
        yield return ("default", section.Parts[kind + "default"]);
    }

    /// <summary>
    /// One description of the page for each section. Null for one that has no properties, because
    /// its size depends on the computer.
    /// </summary>
    public List<string?> Pages() =>
        [.. sections.Select((section, index) => section.Properties == null ? null : Page(section, section.Properties, index))];

    string Page(Section section, W.SectionProperties properties, int index)
    {
        var builder = new StringBuilder();
        var size = properties.GetFirstChild<W.PageSize>();
        builder.Append($"size {size?.Width?.InnerText} {size?.Height?.InnerText} {size?.Orient?.InnerText}; ");

        // The gutter is at an edge that depends on the first section.
        var margins = properties.GetFirstChild<W.PageMargin>();
        var edges = new Dictionary<string, int>
        {
            ["left"] = (int?) margins?.Left?.Value ?? 0,
            ["right"] = (int?) margins?.Right?.Value ?? 0,
            ["top"] = margins?.Top?.Value ?? 0,
            ["bottom"] = margins?.Bottom?.Value ?? 0
        };
        var edge = GutterEdge(properties);
        var gutter = (int?) margins?.Gutter?.Value ?? 0;
        edges[edge] += edges[edge] < 0 ? -gutter : gutter;
        builder.Append($"margins {string.Join(" ", edges.OrderBy(_ => _.Key, StringComparer.Ordinal))}; ");

        // Where a header is doesn't show without one.
        if (Shown(section, "header").Any(_ => Story(_.Part) != "nothing"))
        {
            builder.Append($"header {margins?.Header?.InnerText}; ");
        }

        if (Shown(section, "footer").Any(_ => Story(_.Part) != "nothing"))
        {
            builder.Append($"footer {margins?.Footer?.InnerText}; ");
        }

        foreach (var child in properties.ChildElements)
        {
            switch (child)
            {
                case W.PageBorders or
                    W.Columns or
                    W.VerticalTextAlignmentOnPage or
                    W.TitlePage or
                    W.TextDirection or
                    W.BiDi or
                    W.PageNumberType:
                    builder.Append(Value(child) is var value and not "0" ? $"{child.LocalName} {value}; " : "");
                    break;
                // In the first section of a document these are the same.
                case W.LineNumberType lines:
                    var restart = lines.Restart?.InnerText;
                    builder.Append($"lines {lines.CountBy?.InnerText} {lines.Start?.InnerText} {lines.Distance?.InnerText} {(index == 0 && restart == "continuous" ? "newSection" : restart)}; ");
                    break;
                case W.DocGrid grid:
                    var space = (grid.CharacterSpace?.Value ?? 0) / 4096d;
                    builder.Append($"grid {grid.Type?.InnerText} {grid.LinePitch?.InnerText} {Math.Round(grid.Type?.InnerText == "snapToChars" ? space + defaultSize : space, 2).ToString(CultureInfo.InvariantCulture)}; ");
                    break;
            }
        }

        return builder.ToString();
    }

    string GutterEdge(W.SectionProperties properties)
    {
        var isAtTop = settings?.GetFirstChild<W.GutterAtTop>() is { } setting && setting.Val?.Value != false;
        var isLandscape = IsLandscape(properties);
        if (isLandscape != IsLandscape(sections[0].Properties))
        {
            return isAtTop ? "left" : isLandscape ? "top" : "bottom";
        }

        if (isAtTop)
        {
            return "top";
        }

        return properties.GetFirstChild<W.GutterOnRight>() is { } right && right.Val?.Value != false ? "right" : "left";
    }

    static bool IsLandscape(W.SectionProperties? properties) =>
        properties?.GetFirstChild<W.PageSize>()?.Orient?.InnerText == "landscape";

    string Story(OpenXmlPart? part)
    {
        if (part?.RootElement is not { } root ||
            (root.InnerText == "" && !root.Descendants<W.Drawing>().Any() && !root.Descendants<W.Picture>().Any()))
        {
            return "nothing";
        }

        return string.Join("\n", Blocks(root).Select(Describe));
    }

    List<Section> ReadSections()
    {
        var body = main.Document!.Body!;
        var properties = body.Descendants<W.SectionProperties>().ToList<W.SectionProperties?>();
        if (body.LastChild is not W.SectionProperties)
        {
            properties.Add(null);
        }

        var result = new List<Section>();
        var inherited = new Dictionary<string, OpenXmlPart?>();
        foreach (var kind in new[] {"header", "footer"})
        {
            foreach (var type in new[] {"default", "first", "even"})
            {
                inherited[kind + type] = null;
            }
        }

        foreach (var section in properties)
        {
            foreach (var reference in section?.Elements<W.HeaderFooterReferenceType>() ?? [])
            {
                var kind = reference is W.HeaderReference ? "header" : "footer";
                _ = main.TryGetPartById(reference.Id?.Value ?? "", out var part);
                inherited[kind + (reference.Type?.InnerText ?? "default")] = part;
            }

            result.Add(new(section, new(inherited)));
        }

        return result;
    }

    string Describe(W.Table table)
    {
        var look = new Dictionary<string, string>();
        // What a table without a style has at the sides, in a document without a default one.
        var chain = TableChain(table).ToList();
        if (chain.Count == 0)
        {
            look["tblCellMar.left"] = look["tblCellMar.right"] = "10 dxa";
        }

        foreach (var style in chain)
        {
            // Word has its own Normal Table, whatever the document says about it.
            if (IsNormalTable(style))
            {
                look["tblCellMar.left"] = look["tblCellMar.right"] = "108 dxa";
                continue;
            }

            Add(look, "", style.StyleTableProperties);
            Add(look, "row.", style.TableStyleConditionalFormattingTableRowProperties);
            Add(look, "cell.", style.StyleTableCellProperties);
            foreach (var conditional in style.Elements<W.TableStyleProperties>())
            {
                foreach (var properties in conditional.ChildElements)
                {
                    Add(look, $"{conditional.Type?.InnerText}.{properties.LocalName}.", properties as OpenXmlCompositeElement);
                }
            }
        }

        Add(look, "", table.GetFirstChild<W.TableProperties>());
        return "TABLE " + Text(look);
    }

    static bool IsNormalTable(W.Style style) =>
        Type(style) == W.StyleValues.Table &&
        style.StyleName?.Val?.Value == "Normal Table";

    IEnumerable<W.Style> TableChain(W.Table table) =>
        Chain(table.GetFirstChild<W.TableProperties>()?.TableStyle?.Val?.Value, W.StyleValues.Table, tableDefault);

    // From the base to the style itself.
    IEnumerable<W.Style> Chain(string? id, W.StyleValues type, W.Style? fallback)
    {
        var chain = new List<W.Style>();
        var style = id != null && styles.TryGetValue(id, out var found) && Type(found) == type ? found : fallback;
        while (style != null &&
               !chain.Contains(style))
        {
            chain.Insert(0, style);
            style = style.BasedOn?.Val?.Value is { } parent && styles.TryGetValue(parent, out var next) && Type(next) == type
                ? next
                : null;
        }

        return chain;
    }

    string Describe(W.Paragraph paragraph)
    {
        var format = new Dictionary<string, string>();
        var font = new Dictionary<string, string>();
        var defaults = main.StyleDefinitionsPart?.Styles?.DocDefaults;
        if (defaults?.RunPropertiesDefault is { } runDefault)
        {
            font["sz"] = font["szCs"] = "val=20";
            font["rFonts.ascii"] = font["rFonts.hAnsi"] = font["rFonts.eastAsia"] = font["rFonts.cs"] = "Times New Roman";
            Add(font, "", runDefault.RunPropertiesBaseStyle);
        }
        else
        {
            font["sz"] = font["szCs"] = "val=24";
            font["kern"] = "val=2";
            font["ligatures"] = "val=standardContextual";
            font["rFonts.ascii"] = font["rFonts.hAnsi"] = ThemeFont("minorHAnsi");
            font["rFonts.eastAsia"] = ThemeFont("minorEastAsia");
            font["rFonts.cs"] = ThemeFont("minorBidi");
        }

        if (defaults?.ParagraphPropertiesDefault is { } paragraphDefaults)
        {
            Add(format, "", paragraphDefaults.ParagraphPropertiesBaseStyle);
        }
        else
        {
            format["spacing.after"] = "160";
            format["spacing.line"] = "278";
            format["spacing.lineRule"] = "auto";
        }

        if (TableOf(paragraph) is { } table)
        {
            foreach (var style in TableChain(table))
            {
                Add(format, "", style.StyleParagraphProperties);
                Add(font, "", style.StyleRunProperties);
            }
        }

        var properties = paragraph.ParagraphProperties;
        var chain = Chain(properties?.ParagraphStyleId?.Val?.Value, W.StyleValues.Paragraph, paragraphDefault).ToList();
        // A paragraph that is taken out of the list loses its indent too.
        var styled = properties?.NumberingProperties?.NumberingId?.Val?.Value == 0 ? null : StyledList(chain);
        foreach (var style in chain)
        {
            if (styled != null &&
                style.StyleParagraphProperties?.NumberingProperties?.NumberingId != null)
            {
                AddIndent(format, styled.Value.Id, styled.Value.Depth);
            }

            Add(format, "", style.StyleParagraphProperties);
            Add(font, "", style.StyleRunProperties);
            if (Heading(style) is { } level)
            {
                format.TryAdd("outlineLvl", level);
            }
        }

        var direct = properties?.NumberingProperties;
        var list = styled?.Id;
        var depth = styled?.Depth ?? 0;
        if (direct != null)
        {
            depth = direct.NumberingLevelReference?.Val?.Value ?? depth;
            if (direct.NumberingId?.Val?.Value is { } id)
            {
                list = id;
                AddIndent(format, id, depth);
            }
        }

        Add(format, "", properties);
        UsePoints(format);
        // Word leaves out the automatic space before the first paragraph of a document.
        if (paragraph == firstBlock &&
            format.GetValueOrDefault("spacing.beforeAutospacing") == "1")
        {
            format["spacing.before"] = format["spacing.beforeLines"] = format["spacing.beforeAutospacing"] = "0";
        }

        var builder = new StringBuilder();
        builder.Append("PARAGRAPH ").Append(Text(format)).Append(" LIST ").Append(Marker(list, depth));
        if (paragraph.InnerText == "")
        {
            builder.Append(" MARK ").Append(Text(With(font, properties?.ParagraphMarkRunProperties)));
        }

        foreach (var run in paragraph.Descendants<W.Run>())
        {
            // The runs of a text box belong to its own paragraphs.
            if (run.Ancestors<W.Paragraph>().First() != paragraph)
            {
                continue;
            }

            builder.Append("\n  RUN ").Append(Text(With(font, run.RunProperties)));
        }

        return builder.ToString();
    }

    Dictionary<string, string> With(Dictionary<string, string> font, OpenXmlCompositeElement? properties)
    {
        var result = new Dictionary<string, string>(font);
        foreach (var style in Chain(properties?.GetFirstChild<W.RunStyle>()?.Val?.Value, W.StyleValues.Character, null))
        {
            Add(result, "", style.StyleRunProperties);
        }

        Add(result, "", properties);
        return result;
    }

    static string? Heading(W.Style style)
    {
        var name = style.StyleName?.Val?.Value ?? "";
        return name.Length == 9 &&
               name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) &&
               char.IsDigit(name[8])
            ? (name[8] - '1').ToString()
            : null;
    }

    static W.Table? TableOf(OpenXmlElement element)
    {
        foreach (var ancestor in element.Ancestors())
        {
            switch (ancestor)
            {
                case W.Table table:
                    return table;
                case W.TextBoxContent:
                    return null;
            }
        }

        return null;
    }

    // A level belongs to one style, so a style that states the level of another has no number.
    (int Id, int Depth)? StyledList(List<W.Style> chain)
    {
        if (chain.LastOrDefault(_ => _.StyleParagraphProperties?.NumberingProperties != null) is not { } stating ||
            Stated(chain) is not { } stated)
        {
            return null;
        }

        return Owner(stated) is not { } owner || owner == stating ? stated : null;
    }

    static (int Id, int Depth)? Stated(List<W.Style> chain)
    {
        int? depth = null;
        for (var index = chain.Count - 1; index >= 0; index--)
        {
            var numbering = chain[index].StyleParagraphProperties?.NumberingProperties;
            depth ??= numbering?.NumberingLevelReference?.Val?.Value;
            if (numbering?.NumberingId?.Val?.Value is { } id)
            {
                return id == 0 ? null : (id, depth ?? 0);
            }
        }

        return null;
    }

    W.Style? Owner((int Id, int Depth) list)
    {
        if (Definition(list.Id) is not { } definition)
        {
            return null;
        }

        if (owners.TryGetValue((definition, list.Depth), out var owner))
        {
            return owner;
        }

        var candidates = styles
            .Values
            .Where(_ => Type(_) == W.StyleValues.Paragraph &&
                        _.StyleParagraphProperties?.NumberingProperties != null &&
                        Stated([.. Chain(_.StyleId?.Value, W.StyleValues.Paragraph, null)]) is { } stated &&
                        stated.Depth == list.Depth &&
                        Definition(stated.Id) == definition)
            .ToList();
        var named = definition.Elements<W.Level>().FirstOrDefault(_ => _.LevelIndex?.Value == list.Depth)?.ParagraphStyleIdInLevel?.Val?.Value;
        owner = candidates.FirstOrDefault(_ => _.StyleId?.Value == named) ??
                candidates.Where(_ => Heading(_) != null).MinBy(Heading) ??
                candidates.FirstOrDefault();
        owners[(definition, list.Depth)] = owner;
        return owner;
    }

    // Left and right indents can be in characters, which are as wide as the text of the default style.
    void UsePoints(Dictionary<string, string> format)
    {
        // Whole points, because the same width in two units isn't exactly the same. Rounded at a
        // fraction that widths don't have.
        static string Points(double value) =>
            Math.Floor(value + 0.21).ToString(CultureInfo.InvariantCulture) + "pt";

        foreach (var side in new[] {"left", "right"})
        {
            if (format.Remove($"ind.{side}Chars", out var characters) &&
                characters != "0")
            {
                format["ind." + side] = Points(int.Parse(characters, CultureInfo.InvariantCulture) / 100d * characterWidth);
            }
            else if (format.TryGetValue("ind." + side, out var twips) &&
                     int.TryParse(twips, out var value) &&
                     value != 0)
            {
                format["ind." + side] = Points(value / 20d);
            }
        }
    }

    double DefaultSize()
    {
        var size = Chain(null, W.StyleValues.Paragraph, paragraphDefault)
                       .Select(_ => _.StyleRunProperties?.FontSize?.Val?.Value)
                       .LastOrDefault(_ => _ != null) ??
                   main.StyleDefinitionsPart?.Styles?.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle?.FontSize?.Val?.Value ??
                   (main.StyleDefinitionsPart?.Styles?.DocDefaults?.RunPropertiesDefault == null ? "24" : "20");
        return double.Parse(size, CultureInfo.InvariantCulture) / 2;
    }

    double DefaultSpacing() =>
        (Chain(null, W.StyleValues.Paragraph, paragraphDefault)
             .Select(_ => _.StyleRunProperties?.Spacing?.Val?.Value)
             .LastOrDefault(_ => _ != null) ??
         main.StyleDefinitionsPart?.Styles?.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle?.Spacing?.Val?.Value ??
         0) / 20d;

    W.AbstractNum? Definition(int? list)
    {
        if (list is not { } id ||
            !lists.TryGetValue(id, out var instance) ||
            !definitions.TryGetValue(instance.AbstractNumId?.Val?.Value ?? 0, out var definition))
        {
            return null;
        }

        if (definition.NumberingStyleLink?.Val?.Value is { } link &&
            styles.TryGetValue(link, out var style) &&
            style.StyleParagraphProperties?.NumberingProperties?.NumberingId?.Val?.Value is { } linked &&
            lists.TryGetValue(linked, out var linkedInstance) &&
            definitions.TryGetValue(linkedInstance.AbstractNumId?.Val?.Value ?? 0, out var linkedDefinition))
        {
            return linkedDefinition;
        }

        return definition;
    }

    W.Level? Level(int? list, int depth)
    {
        if (Definition(list) is not { } definition)
        {
            return null;
        }

        return lists[list!.Value]
                   .Elements<W.LevelOverride>()
                   .FirstOrDefault(_ => _.LevelIndex?.Value == depth)?
                   .Level ??
               definition
                   .Elements<W.Level>()
                   .FirstOrDefault(_ => _.LevelIndex?.Value == depth);
    }

    void AddIndent(Dictionary<string, string> format, int? list, int depth) =>
        Add(format, "", Level(list, depth)?.PreviousParagraphProperties);

    // The number as well, which shows whether a list goes on from one in another document.
    string Marker(int? list, int depth)
    {
        if (Level(list, depth) is not { } level)
        {
            return "none";
        }

        var id = list!.Value;
        var definition = Definition(id)!.AbstractNumberId!.Value;
        if (!counters.TryGetValue(definition, out var counter))
        {
            counters[definition] = counter = new int[9];
        }

        if (started.Add(id))
        {
            foreach (var restart in lists[id].Elements<W.LevelOverride>())
            {
                if (restart.StartOverrideNumberingValue != null)
                {
                    counter[restart.LevelIndex!.Value] = 0;
                }
            }
        }

        counter[depth]++;
        for (var deeper = depth + 1; deeper < counter.Length; deeper++)
        {
            counter[deeper] = 0;
        }

        var font = new Dictionary<string, string>();
        Add(font, "", level.NumberingSymbolRunProperties);
        var text = level.LevelText?.Val?.Value ?? "";
        return $"{text} {level.NumberingFormat?.Val?.InnerText} {level.StartNumberingValue?.Val?.Value} {level.LevelJustification?.Val?.InnerText} {level.LevelSuffix?.Val?.InnerText} {string.Join(".", counter)} {Text(font)}";
    }

    // Each attribute is a property of its own, apart from the ones that say the same thing in two
    // ways.
    void Add(Dictionary<string, string> look, string prefix, OpenXmlCompositeElement? properties)
    {
        foreach (var element in properties?.ChildElements ?? [])
        {
            switch (element)
            {
                case W.ParagraphStyleId or
                    W.RunStyle or
                    W.TableStyle or
                    W.NumberingProperties or
                    W.SectionProperties or
                    W.ParagraphMarkRunProperties or
                    W.ParagraphPropertiesChange or
                    W.RunPropertiesChange or
                    W.TablePropertiesChange or
                    W.Inserted or
                    W.Deleted or
                    W.MoveFrom or
                    W.MoveTo:
                    break;
                case W.DivId block:
                    look[prefix + "div"] = Div(block.Val?.Value);
                    break;
                case W.RunFonts fonts:
                    Font(look, prefix + "rFonts.ascii", fonts.AsciiTheme, fonts.Ascii);
                    Font(look, prefix + "rFonts.hAnsi", fonts.HighAnsiTheme, fonts.HighAnsi);
                    Font(look, prefix + "rFonts.eastAsia", fonts.EastAsiaTheme, fonts.EastAsia);
                    Font(look, prefix + "rFonts.cs", fonts.ComplexScriptTheme, fonts.ComplexScript);
                    break;
                case W.SpacingBetweenLines or W.Indentation or W.Languages:
                    foreach (var attribute in element.GetAttributes())
                    {
                        var name = attribute.LocalName switch
                        {
                            "start" => "left",
                            "end" => "right",
                            _ => attribute.LocalName
                        };
                        switch (name)
                        {
                            case "hanging":
                                look.Remove($"{prefix}{element.LocalName}.firstLine");
                                break;
                            case "firstLine":
                                look.Remove($"{prefix}{element.LocalName}.hanging");
                                break;
                        }

                        look[$"{prefix}{element.LocalName}.{name}"] = (name, attribute.Value) switch
                        {
                            ("beforeAutospacing" or "afterAutospacing", "true" or "on") => "1",
                            ("beforeAutospacing" or "afterAutospacing", "false" or "off") => "0",
                            _ => attribute.Value ?? ""
                        };
                    }

                    break;
                case W.TableCellMarginDefault or W.TableBorders or W.TableCellBorders or W.ParagraphBorders:
                    foreach (var side in element.ChildElements)
                    {
                        var name = side.LocalName switch
                        {
                            "start" => "left",
                            "end" => "right",
                            _ => side.LocalName
                        };
                        look[$"{prefix}{element.LocalName}.{name}"] = element is W.TableCellMarginDefault
                            ? string.Join(" ", side.GetAttributes().OrderByDescending(_ => _.LocalName).Select(_ => _.Value))
                            : Value(side);
                    }

                    break;
                default:
                    look[prefix + element.LocalName] = Value(element);
                    break;
            }
        }
    }

    // The margins of a block of a web page and the ones it is in.
    string Div(string? id)
    {
        var div = main
            .WebSettingsPart?
            .WebSettings?
            .Descendants<W.Div>()
            .FirstOrDefault(_ => _.Id?.Value == id);
        return string.Join(
            " ",
            div?
                .Ancestors<W.Div>()
                .Prepend(div)
                .SelectMany(_ => _.ChildElements)
                .Where(_ => _ is not W.DivsChild)
                .Select(_ => _.OuterXml) ?? ["0"]);
    }

    void Font(Dictionary<string, string> look, string key, EnumValue<W.ThemeFontValues>? theme, StringValue? name)
    {
        if (theme?.InnerText is { } reference)
        {
            look[key] = ThemeFont(reference);
        }
        else if (name?.Value is { } value)
        {
            look[key] = value;
        }
    }

    string Value(OpenXmlElement element)
    {
        if (element is W.OnOffType onOff)
        {
            return onOff.Val?.Value == false ? "0" : "1";
        }

        var copy = element.CloneNode(true);
        foreach (var part in copy.Descendants().Prepend(copy).ToList())
        {
            switch (part)
            {
                case W.Color {ThemeColor: { } theme} color:
                    color.Val = ThemeColor(theme, color.ThemeTint, color.ThemeShade, color.Val);
                    color.ThemeColor = null;
                    color.ThemeTint = color.ThemeShade = null;
                    break;
                case W.BorderType {ThemeColor: { } theme} border:
                    border.Color = ThemeColor(theme, border.ThemeTint, border.ThemeShade, border.Color);
                    border.ThemeColor = null;
                    border.ThemeTint = border.ThemeShade = null;
                    break;
                case W.Underline {ThemeColor: { } theme} underline:
                    underline.Color = ThemeColor(theme, underline.ThemeTint, underline.ThemeShade, underline.Color);
                    underline.ThemeColor = null;
                    underline.ThemeTint = underline.ThemeShade = null;
                    break;
                case W.Shading shading:
                    if (shading.ThemeColor is { } front)
                    {
                        shading.Color = ThemeColor(front, shading.ThemeTint, shading.ThemeShade, shading.Color);
                        shading.ThemeColor = null;
                        shading.ThemeTint = shading.ThemeShade = null;
                    }

                    if (shading.ThemeFill is { } back)
                    {
                        shading.Fill = ThemeColor(back, shading.ThemeFillTint, shading.ThemeFillShade, shading.Fill);
                        shading.ThemeFill = null;
                        shading.ThemeFillTint = shading.ThemeFillShade = null;
                    }

                    break;
            }
        }

        // Text effects have a scheme colour as an element, which can have changes to it as children.
        foreach (var scheme in copy.Descendants<W14.SchemeColor>().ToList())
        {
            var fixedColor = new W14.RgbColorModelHex {Val = SchemeColor(scheme.GetAttributes()[0].Value!)};
            foreach (var change in scheme.ChildElements.ToList())
            {
                change.Remove();
                fixedColor.AppendChild(change);
            }

            scheme.InsertBeforeSelf(fixedColor);
            scheme.Remove();
        }

        var attributes = copy.GetAttributes().OrderBy(_ => _.LocalName, StringComparer.Ordinal).ToList();
        if (copy.HasChildren)
        {
            return copy.OuterXml;
        }

        return string.Join(",", attributes.Select(_ => $"{_.LocalName}={_.Value}"));
    }

    string ThemeFont(string reference)
    {
        var scheme = main.ThemePart?.Theme?.ThemeElements?.FontScheme;
        A.FontCollectionType? collection = reference.StartsWith("major", StringComparison.Ordinal)
            ? scheme?.MajorFont
            : scheme?.MinorFont;
        var languages = settings?.Descendants<W.ThemeFontLanguages>().FirstOrDefault();
        var (font, language) = reference switch
        {
            "majorEastAsia" or "minorEastAsia" => (collection?.EastAsianFont?.Typeface?.Value, languages?.EastAsia?.Value),
            "majorBidi" or "minorBidi" => (collection?.ComplexScriptFont?.Typeface?.Value, languages?.Bidi?.Value),
            "majorAscii" or "majorHAnsi" => (collection?.LatinFont?.Typeface?.Value ?? "Aptos Display", null),
            _ => (collection?.LatinFont?.Typeface?.Value ?? "Aptos", null)
        };
        if (font is { Length: > 0 })
        {
            return font;
        }

        var script = language switch
        {
            "ja-JP" => "Jpan",
            "ko-KR" => "Hang",
            "zh-CN" => "Hans",
            "zh-TW" => "Hant",
            "ar-SA" => "Arab",
            "he-IL" => "Hebr",
            "th-TH" => "Thai",
            "ug-CN" => "Uigh",
            _ => null
        };
        return collection?
                   .Elements<A.SupplementalFont>()
                   .FirstOrDefault(_ => _.Script?.Value == script)?
                   .Typeface?
                   .Value ??
               "theme font";
    }

    string ThemeColor(EnumValue<W.ThemeColorValues> reference, StringValue? tint, StringValue? shade, StringValue? stated)
    {
        var mapping = settings?.Descendants<W.ColorSchemeMapping>().FirstOrDefault();
        var name = reference.InnerText switch
        {
            "background1" => mapping?.Background1?.InnerText ?? "light1",
            "text1" => mapping?.Text1?.InnerText ?? "dark1",
            "background2" => mapping?.Background2?.InnerText ?? "light2",
            "text2" => mapping?.Text2?.InnerText ?? "dark2",
            var other => other ?? ""
        };
        var element = name switch
        {
            "dark1" => "dk1",
            "light1" => "lt1",
            "dark2" => "dk2",
            "light2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            _ => name
        };
        var value = NamedColor(element);

        // Word writes what a tint works out to next to the reference.
        return tint == null && shade == null
            ? value
            : stated?.Value?.ToUpperInvariant() ?? $"{value} {tint?.Value} {shade?.Value}";
    }

    string SchemeColor(string reference)
    {
        var mapping = settings?.Descendants<W.ColorSchemeMapping>().FirstOrDefault();
        return NamedColor(
            reference switch
            {
                "bg1" when mapping?.Background1?.Value != W.ColorSchemeIndexValues.Dark1 => "lt1",
                "bg1" => "dk1",
                "tx1" when mapping?.Text1?.Value != W.ColorSchemeIndexValues.Light1 => "dk1",
                "tx1" => "lt1",
                "bg2" when mapping?.Background2?.Value != W.ColorSchemeIndexValues.Dark2 => "lt2",
                "bg2" => "dk2",
                "tx2" when mapping?.Text2?.Value != W.ColorSchemeIndexValues.Light2 => "dk2",
                "tx2" => "lt2",
                _ => reference
            });
    }

    string NamedColor(string element)
    {
        var color = main
            .ThemePart?
            .Theme?
            .ThemeElements?
            .ColorScheme?
            .Elements<A.Color2Type>()
            .FirstOrDefault(_ => _.LocalName == element);
        var value = color?.RgbColorModelHex?.Val?.Value ??
                    color?.SystemColor?.LastColor?.Value ??
                    office.GetValueOrDefault(element, element);
        return value.ToUpperInvariant();
    }

    // What Word uses for a document without a theme: the one that new documents have since 2023.
    static readonly Dictionary<string, string> office = new()
    {
        ["dk1"] = "000000",
        ["lt1"] = "FFFFFF",
        ["dk2"] = "0E2841",
        ["lt2"] = "E8E8E8",
        ["accent1"] = "156082",
        ["accent2"] = "E97132",
        ["accent3"] = "196B24",
        ["accent4"] = "0F9ED5",
        ["accent5"] = "A02B93",
        ["accent6"] = "4EA72E",
        ["hlink"] = "467886",
        ["folHlink"] = "96607D"
    };

    static readonly Dictionary<string, string> neutral = new()
    {
        ["spacing.before"] = "0",
        ["spacing.after"] = "0",
        ["spacing.line"] = "240",
        ["spacing.lineRule"] = "auto",
        ["ind.left"] = "0",
        ["ind.right"] = "0",
        ["ind.firstLine"] = "0",
        ["jc"] = "val=left",
        ["widowControl"] = "1",
        ["kinsoku"] = "1",
        ["wordWrap"] = "1",
        ["overflowPunct"] = "1",
        ["autoSpaceDE"] = "1",
        ["autoSpaceDN"] = "1",
        ["adjustRightInd"] = "1",
        ["snapToGrid"] = "1",
        ["kern"] = "val=0",
        ["color"] = "val=auto",
        ["u"] = "val=none",
        ["ligatures"] = "val=none",
        ["textAlignment"] = "val=auto",
        ["tblInd"] = "type=dxa,w=0",
        ["tblCellMar.top"] = "0 dxa",
        ["tblCellMar.bottom"] = "0 dxa",
        ["tblCellMar.left"] = "0 dxa",
        ["tblCellMar.right"] = "0 dxa"
    };

    static string Text(Dictionary<string, string> look) =>
        string.Join(
            ";",
            look
                .Where(_ => !neutral.TryGetValue(_.Key, out var value) || value != _.Value)
                .Where(_ => _.Value != "0" || neutral.ContainsKey(_.Key))
                .OrderBy(_ => _.Key, StringComparer.Ordinal)
                .Select(_ => $"{_.Key}:{_.Value}"));
}
