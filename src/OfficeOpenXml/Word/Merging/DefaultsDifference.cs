using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;
using W14 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// What a style has to state for content to keep the document defaults it was written with, in a
/// document that has others.
/// </summary>
/// <remarks>
/// The defaults are once per document, and everything that a style doesn't state comes from them.
/// So the difference goes into the styles that the others are based on. A property that only the
/// existing document has a default for is turned off there, such as a space after every paragraph.
/// </remarks>
sealed class DefaultsDifference
{
    readonly List<OpenXmlElement> run;
    readonly List<OpenXmlElement> paragraph;

    DefaultsDifference(List<OpenXmlElement> run, List<OpenXmlElement> paragraph)
    {
        this.run = run;
        this.paragraph = paragraph;
    }

    internal static DefaultsDifference None { get; } = new([], []);

    internal static DefaultsDifference Between(
        MainDocumentPart source,
        ThemeLook sourceTheme,
        ThemeFlattener flattener,
        MainDocumentPart target,
        ThemeLook targetTheme)
    {
        var from = DefaultsOf(source);
        var to = DefaultsOf(target);
        var run = Difference(
            RunDefaults(from),
            RunDefaults(to),
            sourceTheme,
            targetTheme);
        var paragraph = Difference(
            ParagraphDefaults(from),
            ParagraphDefaults(to),
            sourceTheme,
            targetTheme);
        foreach (var element in run.Concat(paragraph))
        {
            flattener.Apply(element);
            // Word knows which fonts a document has when it states none and has no theme. Other
            // programs need the name.
            if (element is W.RunFonts fonts &&
                from?.RunPropertiesDefault == null &&
                targetTheme.Elements == null)
            {
                flattener.WriteNames(fonts);
            }
        }

        return new(run, paragraph);
    }

    internal bool Any => run.Count > 0 || paragraph.Count > 0;

    /// <summary>
    /// Writes the difference into a style, under what it states itself.
    /// </summary>
    internal void WriteInto(W.Style style)
    {
        if (run.Count > 0)
        {
            var merged = new W.StyleRunProperties();
            Merge(merged, run, style.StyleRunProperties);
            style.StyleRunProperties = merged;
        }

        if (paragraph.Count > 0)
        {
            var merged = new W.StyleParagraphProperties();
            Merge(merged, paragraph, style.StyleParagraphProperties);
            style.StyleParagraphProperties = merged;
        }
    }

    static void Merge(OpenXmlCompositeElement merged, List<OpenXmlElement> difference, OpenXmlCompositeElement? stated)
    {
        foreach (var element in difference)
        {
            SchemaOrder.Place(merged, element.CloneNode(true));
        }

        if (stated != null)
        {
            PropertiesOverlay.Apply(merged, stated);
        }
    }

    static W.DocDefaults? DefaultsOf(MainDocumentPart main) =>
        main.StyleDefinitionsPart?.Styles?.GetFirstChild<W.DocDefaults>();

    // Word fills in each half that is missing. In one that is there, a missing size is 10pt and a
    // missing font is Times New Roman.
    internal static OpenXmlCompositeElement RunDefaults(W.DocDefaults? defaults)
    {
        if (defaults?.RunPropertiesDefault is not { } stated)
        {
            return ImpliedRunDefaults();
        }

        var properties = (W.RunPropertiesBaseStyle?) stated.RunPropertiesBaseStyle?.CloneNode(true) ?? new();
        properties.FontSize ??= new()
        {
            Val = "20"
        };
        properties.FontSizeComplexScript ??= new()
        {
            Val = "20"
        };

        var fonts = properties.RunFonts ??= new();
        if (fonts.AsciiTheme == null)
        {
            fonts.Ascii ??= fallbackFont;
        }

        if (fonts.HighAnsiTheme == null)
        {
            fonts.HighAnsi ??= fallbackFont;
        }

        if (fonts.EastAsiaTheme == null)
        {
            fonts.EastAsia ??= fallbackFont;
        }

        if (fonts.ComplexScriptTheme == null)
        {
            fonts.ComplexScript ??= fallbackFont;
        }

        return properties;
    }

    const string fallbackFont = "Times New Roman";

    // The body font of the theme. NewDocumentDefaults names a font in its place, because other
    // programs don't agree with Word about a document without a theme.
    static W.RunPropertiesBaseStyle ImpliedRunDefaults()
    {
        var properties = new W.RunPropertiesBaseStyle
        {
            RunFonts = new()
            {
                AsciiTheme = W.ThemeFontValues.MinorHighAnsi,
                HighAnsiTheme = W.ThemeFontValues.MinorHighAnsi,
                EastAsiaTheme = W.ThemeFontValues.MinorEastAsia,
                ComplexScriptTheme = W.ThemeFontValues.MinorBidi
            },
            FontSize = new()
            {
                Val = "24"
            },
            FontSizeComplexScript = new()
            {
                Val = "24"
            },
            Kern = new()
            {
                Val = 2
            }
        };
        SchemaOrder.Place(
            properties,
            new W14.Ligatures
            {
                Val = W14.LigaturesValues.StandardContextual
            });
        return properties;
    }

    static OpenXmlCompositeElement ParagraphDefaults(W.DocDefaults? defaults)
    {
        if (defaults?.ParagraphPropertiesDefault is { } stated)
        {
            return (W.ParagraphPropertiesBaseStyle?) stated.ParagraphPropertiesBaseStyle?.CloneNode(true) ??
                   new W.ParagraphPropertiesBaseStyle();
        }

        return (W.ParagraphPropertiesBaseStyle) NewDocumentDefaults
            .DocDefaults()
            .ParagraphPropertiesDefault!
            .ParagraphPropertiesBaseStyle!
            .CloneNode(true);
    }

    static List<OpenXmlElement> Difference(
        OpenXmlCompositeElement source,
        OpenXmlCompositeElement target,
        ThemeLook sourceTheme,
        ThemeLook targetTheme)
    {
        var result = new List<OpenXmlElement>();
        foreach (var stated in source.ChildElements)
        {
            var existing = target.ChildElements.FirstOrDefault(_ => _.GetType() == stated.GetType());
            var compared = existing ?? Neutral(stated);
            if (compared != null &&
                Canonical(stated, sourceTheme) == Canonical(compared, targetTheme))
            {
                continue;
            }

            var copy = stated.CloneNode(true);
            if (existing != null)
            {
                StateMissing(copy, existing);
            }

            result.Add(copy);
        }

        foreach (var existing in target.ChildElements)
        {
            if (source.ChildElements.Any(_ => _.GetType() == existing.GetType()) ||
                Neutral(existing) is not { } neutral ||
                Canonical(neutral, targetTheme) == Canonical(existing, targetTheme))
            {
                continue;
            }

            result.Add(neutral);
        }

        return result;
    }

    // Spacing and indents are merged attribute by attribute, so one that only the existing document
    // states would still apply.
    static void StateMissing(OpenXmlElement copy, OpenXmlElement existing)
    {
        if (copy is not (W.SpacingBetweenLines or W.Indentation))
        {
            return;
        }

        var stated = copy.GetAttributes().Select(_ => _.LocalName).ToList();
        foreach (var attribute in existing.GetAttributes())
        {
            if (!stated.Contains(attribute.LocalName))
            {
                Set(copy, attribute.LocalName, NeutralAttribute(attribute.LocalName));
            }
        }
    }

    static string NeutralAttribute(string name) =>
        name switch
        {
            "line" => "240",
            "lineRule" => "auto",
            _ => "0"
        };

    // The element that has the effect of stating nothing.
    static OpenXmlElement? Neutral(OpenXmlElement element)
    {
        switch (element)
        {
            case W.SpacingBetweenLines:
                return With(element, ("before", "0"), ("after", "0"), ("line", "240"), ("lineRule", "auto"));
            case W.Indentation:
                return With(element, ("left", "0"), ("right", "0"), ("firstLine", "0"));
            case W.Shading:
                return With(element, ("val", "clear"), ("color", "auto"), ("fill", "auto"));
            case W.ParagraphBorders:
            {
                var neutral = element.CloneNode(true);
                foreach (var border in neutral.ChildElements.OfType<W.BorderType>())
                {
                    border.ClearAllAttributes();
                    border.Val = W.BorderValues.Nil;
                }

                return neutral;
            }
            case W.OnOffType:
                return With(element, ("val", IsOnByDefault(element.LocalName) ? "1" : "0"));
        }

        var value = element.LocalName switch
        {
            "color" or "textAlignment" => "auto",
            "kern" or "position" or "spacing" => "0",
            "w" => "100",
            "highlight" or "u" or "effect" or "bdr" or "em" or "ligatures" => "none",
            "vertAlign" => "baseline",
            "jc" => "left",
            "outlineLvl" => "9",
            _ => null
        };

        return value == null ? null : With(element, ("val", value));
    }

    static OpenXmlElement With(OpenXmlElement element, params (string Name, string Value)[] attributes)
    {
        var result = element.CloneNode(false);
        result.ClearAllAttributes();
        foreach (var (name, value) in attributes)
        {
            Set(result, name, value);
        }

        return result;
    }

    // Attributes of Word's elements are in the namespace of the element.
    static void Set(OpenXmlElement element, string name, string value) =>
        element.SetAttribute(new(element.Prefix, name, element.NamespaceUri, value));

    static bool IsOnByDefault(string name) =>
        name is
            "widowControl" or
            "kinsoku" or
            "wordWrap" or
            "overflowPunct" or
            "autoSpaceDE" or
            "autoSpaceDN" or
            "adjustRightInd" or
            "snapToGrid";

    // Two elements with the same text here have the same effect.
    static string Canonical(OpenXmlElement element, ThemeLook theme)
    {
        switch (element)
        {
            case W.RunFonts fonts:
                return string.Join(
                    "|",
                    Font(fonts.AsciiTheme, fonts.Ascii, theme),
                    Font(fonts.HighAnsiTheme, fonts.HighAnsi, theme),
                    Font(fonts.EastAsiaTheme, fonts.EastAsia, theme),
                    Font(fonts.ComplexScriptTheme, fonts.ComplexScript, theme));
            case W.OnOffType onOff:
                return onOff.Val?.Value == false ? "0" : "1";
        }

        var attributes = element
            .GetAttributes()
            .ToDictionary(_ => _.LocalName, _ => _.Value ?? "", StringComparer.Ordinal);
        if (element is W.SpacingBetweenLines or W.Indentation)
        {
            foreach (var attribute in Neutral(element)!.GetAttributes())
            {
                if (!attributes.ContainsKey(attribute.LocalName))
                {
                    attributes[attribute.LocalName] = attribute.Value ?? "";
                }
            }
        }

        var builder = new StringBuilder();
        foreach (var attribute in attributes.OrderBy(_ => _.Key, StringComparer.Ordinal))
        {
            builder.Append(attribute.Key).Append('=').Append(attribute.Value).Append(';');
        }

        foreach (var child in element.ChildElements)
        {
            builder.Append(child.LocalName).Append('(').Append(Canonical(child, theme)).Append(')');
        }

        return builder.ToString();
    }

    static string Font(EnumValue<W.ThemeFontValues>? reference, StringValue? name, ThemeLook theme)
    {
        if (reference?.InnerText is { } text)
        {
            return theme.Font(text) ?? text;
        }

        return name?.Value ?? fallbackFont;
    }
}
