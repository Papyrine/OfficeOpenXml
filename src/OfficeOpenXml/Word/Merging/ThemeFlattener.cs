using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;
using W = OfficeOpenXml.Wordprocessing;
using W14 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// Writes the theme references of appended content as the fonts and colours they stand for, when
/// the document it goes to has a theme where they would stand for others.
/// </summary>
/// <remarks>
/// Fonts and colours are decided separately. The themes of two documents often have the same
/// colours and other fonts, and a reference that means the same in both is worth keeping, because
/// it still follows the theme when somebody changes that.
/// <para>
/// Widths in characters depend on the document in the same way, so they are converted with it.
/// </para>
/// </remarks>
sealed class ThemeFlattener
{
    readonly ThemeLook source;
    readonly CharacterGrid grid;
    readonly bool fonts;
    readonly bool colors;

    internal ThemeFlattener(ThemeLook source, ThemeLook target, CharacterGrid grid)
    {
        this.source = source;
        this.grid = grid;
        fonts = !source.HasSameFonts(target);
        colors = !source.HasSameColors(target);
    }

    /// <summary>
    /// Whether the themes differ.
    /// </summary>
    internal bool IsNeeded => fonts || colors;

    /// <summary>
    /// Flattens an element and everything in it. Once for each copy, or its widths are wrong.
    /// </summary>
    internal void Apply(OpenXmlElement root)
    {
        if (!IsNeeded && !grid.IsNeeded)
        {
            return;
        }

        foreach (var element in root.Descendants().Prepend(root).ToList())
        {
            grid.Apply(element);
            if (fonts)
            {
                FlattenFonts(element);
            }

            if (colors)
            {
                FlattenColors(element);
            }
        }
    }

    void FlattenFonts(OpenXmlElement element)
    {
        switch (element)
        {
            case W.RunFonts runFonts:
                WriteNames(runFonts);
                break;
            case A.TextFontType { Typeface.Value: ['+', ..] typeface } font:
                if (source.Font(typeface) is { } name)
                {
                    font.Typeface = name;
                }

                break;
        }
    }

    /// <summary>
    /// Writes the names of the fonts that an element refers to, whether the themes differ or not.
    /// </summary>
    /// <remarks>
    /// Word uses the theme reference rather than the name next to it, so the reference has to go. One
    /// the theme has no font for is kept. It is the same one in most themes: East Asian text in a
    /// document that isn't set up for any.
    /// </remarks>
    internal void WriteNames(W.RunFonts fonts)
    {
        if (Resolve(fonts.AsciiTheme) is { } ascii)
        {
            fonts.Ascii = ascii;
            fonts.AsciiTheme = null;
        }

        if (Resolve(fonts.HighAnsiTheme) is { } highAnsi)
        {
            fonts.HighAnsi = highAnsi;
            fonts.HighAnsiTheme = null;
        }

        if (Resolve(fonts.EastAsiaTheme) is { } eastAsia)
        {
            fonts.EastAsia = eastAsia;
            fonts.EastAsiaTheme = null;
        }

        if (Resolve(fonts.ComplexScriptTheme) is { } complexScript)
        {
            fonts.ComplexScript = complexScript;
            fonts.ComplexScriptTheme = null;
        }
    }

    string? Resolve(EnumValue<W.ThemeFontValues>? reference) =>
        reference?.InnerText is { } name ? source.Font(name) : null;

    void FlattenColors(OpenXmlElement element)
    {
        switch (element)
        {
            case W.Color { ThemeColor: { } theme } color:
                color.Val = Resolve(theme, color.ThemeTint, color.ThemeShade, color.Val);
                color.ThemeColor = null;
                color.ThemeTint = null;
                color.ThemeShade = null;
                break;
            case W.Underline { ThemeColor: { } theme } underline:
                underline.Color = Resolve(theme, underline.ThemeTint, underline.ThemeShade, underline.Color);
                underline.ThemeColor = null;
                underline.ThemeTint = null;
                underline.ThemeShade = null;
                break;
            case W.BorderType { ThemeColor: { } theme } border:
                border.Color = Resolve(theme, border.ThemeTint, border.ThemeShade, border.Color);
                border.ThemeColor = null;
                border.ThemeTint = null;
                border.ThemeShade = null;
                break;
            case W.Shading shading:
                FlattenColors(shading);
                break;
            case W.DocumentBackground { ThemeColor: { } theme } background:
                background.Color = Resolve(theme, background.ThemeTint, background.ThemeShade, background.Color);
                background.ThemeColor = null;
                background.ThemeTint = null;
                background.ThemeShade = null;
                break;
            case A.SchemeColor { Val.InnerText: { } reference } scheme
                when source.Color(reference) is { } value:
                Replace(
                    scheme,
                    new A.RgbColorModelHex
                    {
                        Val = value
                    });
                break;
            case W14.SchemeColor { Val.InnerText: { } reference } scheme
                when source.Color(reference) is { } value:
                Replace(
                    scheme,
                    new W14.RgbColorModelHex
                    {
                        Val = value
                    });
                break;
            default:
                if (element.NamespaceUri == vmlNamespace)
                {
                    FlattenVml(element);
                }

                break;
        }
    }

    void FlattenColors(W.Shading shading)
    {
        if (shading.ThemeColor is { } color)
        {
            shading.Color = Resolve(color, shading.ThemeTint, shading.ThemeShade, shading.Color);
            shading.ThemeColor = null;
            shading.ThemeTint = null;
            shading.ThemeShade = null;
        }

        if (shading.ThemeFill is { } fill)
        {
            shading.Fill = Resolve(fill, shading.ThemeFillTint, shading.ThemeFillShade, shading.Fill);
            shading.ThemeFill = null;
            shading.ThemeFillTint = null;
            shading.ThemeFillShade = null;
        }
    }

    // The transformations, such as lumMod, are children of the colour, and apply to either kind.
    static void Replace(OpenXmlElement scheme, OpenXmlElement literal)
    {
        foreach (var child in scheme.ChildElements.ToList())
        {
            child.Remove();
            literal.AppendChild(child);
        }

        scheme.Parent?.ReplaceChild(literal, scheme);
    }

    const string vmlNamespace = "urn:schemas-microsoft-com:vml";

    // Word writes a theme colour in VML as the value and its index in the theme, such as
    // "#4f81bd [3204]".
    static void FlattenVml(OpenXmlElement element)
    {
        foreach (var attribute in element.GetAttributes())
        {
            if (attribute.Value is not { } value ||
                value.Length == 0 ||
                value[value.Length - 1] != ']')
            {
                continue;
            }

            var start = value.LastIndexOf(" [", StringComparison.Ordinal);
            if (start <= 0 ||
                !value
                    .Skip(start + 2)
                    .Take(value.Length - start - 3)
                    .All(_ => _ is >= '0' and <= '9'))
            {
                continue;
            }

            element.SetAttribute(new(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, value.Substring(0, start)));
        }
    }

    /// <summary>
    /// The value to write for a theme colour.
    /// </summary>
    /// <remarks>
    /// Word writes the value next to the reference, and that one is exact. Other programs leave it
    /// out, or write black, because Word ignores it. So it is only used when it is about what the
    /// reference works out to.
    /// </remarks>
    string Resolve(EnumValue<W.ThemeColorValues> reference, StringValue? tint, StringValue? shade, StringValue? stated)
    {
        if (source.Color(reference.InnerText ?? "") is not { } color)
        {
            return stated?.Value ?? "auto";
        }

        var computed = Tinted(color, ByteOf(tint), ByteOf(shade));
        if (stated?.Value is { } value &&
            IsAbout(value, computed))
        {
            return value;
        }

        return computed;
    }

    static int? ByteOf(StringValue? value)
    {
        if (int.TryParse(value?.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var result))
        {
            return result;
        }

        return null;
    }

    static bool IsAbout(string first, string second)
    {
        if (!TryParse(first, out var firstChannels) ||
            !TryParse(second, out var secondChannels))
        {
            return false;
        }

        return Math.Abs(firstChannels.Red - secondChannels.Red) <= tolerance &&
               Math.Abs(firstChannels.Green - secondChannels.Green) <= tolerance &&
               Math.Abs(firstChannels.Blue - secondChannels.Blue) <= tolerance;
    }

    const int tolerance = 3;

    static bool TryParse(string value, out (int Red, int Green, int Blue) channels)
    {
        channels = default;
        if (value.Length != 6 ||
            !int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var number))
        {
            return false;
        }

        channels = ((number >> 16) & 255, (number >> 8) & 255, number & 255);
        return true;
    }

    // A tint moves the luminance towards white and a shade towards black, each by what is missing to
    // 255.
    static string Tinted(string color, int? tint, int? shade)
    {
        if ((tint == null && shade == null) ||
            !TryParse(color, out var channels))
        {
            return color;
        }

        var red = channels.Red / 255d;
        var green = channels.Green / 255d;
        var blue = channels.Blue / 255d;
        var largest = Math.Max(red, Math.Max(green, blue));
        var smallest = Math.Min(red, Math.Min(green, blue));
        var luminance = (largest + smallest) / 2;
        var range = largest - smallest;
        var saturation = range == 0 ? 0 : range / (1 - Math.Abs(2 * luminance - 1));

        var changed = luminance;
        if (tint is { } tintValue)
        {
            changed = changed * tintValue / 255 + (1 - tintValue / 255d);
        }

        if (shade is { } shadeValue)
        {
            changed = changed * shadeValue / 255;
        }

        // The hue stays, so each channel keeps its place between the smallest and the largest.
        var changedRange = (1 - Math.Abs(2 * changed - 1)) * saturation;
        var changedSmallest = changed - changedRange / 2;
        return Channel(red) + Channel(green) + Channel(blue);

        string Channel(double value)
        {
            var place = range == 0 ? 0 : (value - smallest) / range;
            var result = (int) Math.Round((changedSmallest + place * changedRange) * 255);
            return Math.Min(255, Math.Max(0, result)).ToString("X2", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// Gives a copied chart the theme of the document it comes from.
    /// </summary>
    /// <remarks>
    /// A chart can have a theme of its own, which is what Word gives one that is pasted with its
    /// source formatting. Writing its colours out would not do, because a series without a colour
    /// gets one from the theme.
    /// </remarks>
    internal void KeepTheme(OpenXmlPart part)
    {
        if (!IsNeeded ||
            source.Elements is not { } elements)
        {
            return;
        }

        switch (part)
        {
            case ChartPart { ThemeOverridePart: null, ChartSpace: { } space } chart:
                AddOverride(chart.AddNewPart<ThemeOverridePart>(), elements);
                if (space.GetFirstChild<C.ColorMapOverride>() == null)
                {
                    // It has no typed property, and comes right before these.
                    var next = space.ChildElements.FirstOrDefault(_ => _ is C.PivotSource or C.Protection or C.Chart);
                    space.InsertBefore(Mapping(), next);
                }

                break;
            case ExtendedChartPart { ThemeOverridePart: null } chart:
                AddOverride(chart.AddNewPart<ThemeOverridePart>(), elements);
                break;
        }
    }

    static void AddOverride(ThemeOverridePart part, A.ThemeElements elements) =>
        part.ThemeOverride = new()
        {
            ColorScheme = (A.ColorScheme?) elements.ColorScheme?.CloneNode(true),
            FontScheme = (A.FontScheme?) elements.FontScheme?.CloneNode(true),
            FormatScheme = (A.FormatScheme?) elements.FormatScheme?.CloneNode(true)
        };

    C.ColorMapOverride Mapping()
    {
        var mapping = source.Mapping;
        return new()
        {
            Background1 = Index(mapping?.Background1, A.ColorSchemeIndexValues.Light1),
            Text1 = Index(mapping?.Text1, A.ColorSchemeIndexValues.Dark1),
            Background2 = Index(mapping?.Background2, A.ColorSchemeIndexValues.Light2),
            Text2 = Index(mapping?.Text2, A.ColorSchemeIndexValues.Dark2),
            Accent1 = Index(mapping?.Accent1, A.ColorSchemeIndexValues.Accent1),
            Accent2 = Index(mapping?.Accent2, A.ColorSchemeIndexValues.Accent2),
            Accent3 = Index(mapping?.Accent3, A.ColorSchemeIndexValues.Accent3),
            Accent4 = Index(mapping?.Accent4, A.ColorSchemeIndexValues.Accent4),
            Accent5 = Index(mapping?.Accent5, A.ColorSchemeIndexValues.Accent5),
            Accent6 = Index(mapping?.Accent6, A.ColorSchemeIndexValues.Accent6),
            Hyperlink = Index(mapping?.Hyperlink, A.ColorSchemeIndexValues.Hyperlink),
            FollowedHyperlink = Index(mapping?.FollowedHyperlink, A.ColorSchemeIndexValues.FollowedHyperlink)
        };
    }

    static A.ColorSchemeIndexValues Index(EnumValue<W.ColorSchemeIndexValues>? value, A.ColorSchemeIndexValues fallback) =>
        value?.InnerText switch
        {
            "dark1" => A.ColorSchemeIndexValues.Dark1,
            "light1" => A.ColorSchemeIndexValues.Light1,
            "dark2" => A.ColorSchemeIndexValues.Dark2,
            "light2" => A.ColorSchemeIndexValues.Light2,
            "accent1" => A.ColorSchemeIndexValues.Accent1,
            "accent2" => A.ColorSchemeIndexValues.Accent2,
            "accent3" => A.ColorSchemeIndexValues.Accent3,
            "accent4" => A.ColorSchemeIndexValues.Accent4,
            "accent5" => A.ColorSchemeIndexValues.Accent5,
            "accent6" => A.ColorSchemeIndexValues.Accent6,
            "hyperlink" => A.ColorSchemeIndexValues.Hyperlink,
            "followedHyperlink" => A.ColorSchemeIndexValues.FollowedHyperlink,
            _ => fallback
        };
}
