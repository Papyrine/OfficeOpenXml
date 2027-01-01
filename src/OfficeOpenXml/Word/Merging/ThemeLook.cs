using A = OfficeOpenXml.Drawing;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// The fonts and colours that the theme references of a document stand for.
/// </summary>
/// <remarks>
/// A reference such as <c>asciiTheme="minorHAnsi"</c> or <c>themeColor="accent1"</c> only means
/// something with the theme of its own document. Moved to a document with another theme, it is a
/// different font or colour.
/// </remarks>
sealed class ThemeLook
{
    static readonly string[] colorNames =
    [
        "dk1",
        "lt1",
        "dk2",
        "lt2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hlink",
        "folHlink"
    ];

    // The names of CT_ColorSchemeMapping, which Word's settings also use as values.
    static readonly string[] mappedNames =
    [
        "bg1",
        "t1",
        "bg2",
        "t2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hyperlink",
        "followedHyperlink"
    ];

    readonly Dictionary<string, string> colors = new(StringComparer.Ordinal);
    readonly Dictionary<string, string?> fonts = new(StringComparer.Ordinal);

    internal ThemeLook(MainDocumentPart main)
    {
        var settings = main.DocumentSettingsPart?.Settings;
        Elements = main.ThemePart?.Theme?.ThemeElements;
        ReadFonts(Elements?.FontScheme, settings?.Descendants<W.ThemeFontLanguages>().FirstOrDefault());
        Mapping = settings?.Descendants<W.ColorSchemeMapping>().FirstOrDefault();
        ReadColors(Elements?.ColorScheme);
    }

    /// <summary>
    /// The theme itself, or null for a document without one.
    /// </summary>
    internal A.ThemeElements? Elements { get; }

    /// <summary>
    /// Which theme colours the background and text colours are, or null for the usual ones.
    /// </summary>
    internal W.ColorSchemeMapping? Mapping { get; }

    internal bool HasSameFonts(ThemeLook other) =>
        HasSame(fonts, other.fonts);

    internal bool HasSameColors(ThemeLook other) =>
        HasSame(colors, other.colors);

    static bool HasSame<T>(Dictionary<string, T> first, Dictionary<string, T> second) =>
        first.Count == second.Count &&
        first.All(_ =>
            second.TryGetValue(_.Key, out var value) &&
            EqualityComparer<T>.Default.Equals(_.Value, value));

    /// <summary>
    /// The font that a reference stands for, in the form of <c>w:rFonts</c> (<c>minorHAnsi</c>) or
    /// of a drawing (<c>+mn-lt</c>). Null when the theme doesn't name one.
    /// </summary>
    internal string? Font(string reference)
    {
        var key = reference switch
        {
            "majorAscii" or "majorHAnsi" => "+mj-lt",
            "majorEastAsia" => "+mj-ea",
            "majorBidi" => "+mj-cs",
            "minorAscii" or "minorHAnsi" => "+mn-lt",
            "minorEastAsia" => "+mn-ea",
            "minorBidi" => "+mn-cs",
            _ => reference
        };

        return fonts.TryGetValue(key, out var font) ? font : null;
    }

    /// <summary>
    /// The colour that a reference stands for, as six hexadecimal digits. It can have the name that
    /// Word's markup uses (<c>background1</c>) or the one of a drawing (<c>bg1</c>). Null for a
    /// reference that isn't a theme colour, such as <c>phClr</c>.
    /// </summary>
    internal string? Color(string reference)
    {
        var key = reference switch
        {
            "background1" => "bg1",
            "text1" or "t1" => "tx1",
            "background2" => "bg2",
            "text2" or "t2" => "tx2",
            "dark1" => "dk1",
            "light1" => "lt1",
            "dark2" => "dk2",
            "light2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            _ => reference
        };

        return colors.TryGetValue(key, out var color) ? color : null;
    }

    void ReadFonts(A.FontScheme? scheme, W.ThemeFontLanguages? languages)
    {
        // What Word uses in a document without a theme: the one it gives new documents.
        ReadFonts("+mj", scheme?.MajorFont, scheme == null ? "Aptos Display" : fallbackFont, languages);
        ReadFonts("+mn", scheme?.MinorFont, scheme == null ? "Aptos" : fallbackFont, languages);
    }

    const string fallbackFont = "Times New Roman";

    void ReadFonts(string prefix, A.FontCollectionType? collection, string fallback, W.ThemeFontLanguages? languages)
    {
        fonts[prefix + "-lt"] = Name(collection?.LatinFont) ?? fallback;
        fonts[prefix + "-ea"] = Name(collection?.EastAsianFont) ?? ForScript(collection, languages?.EastAsia?.Value);
        fonts[prefix + "-cs"] = Name(collection?.ComplexScriptFont) ?? ForScript(collection, languages?.Bidi?.Value);
    }

    static string? Name(A.TextFontType? font) =>
        font?.Typeface?.Value is { Length: > 0 } name ? name : null;

    // Most themes leave the East Asian and complex script fonts empty, and list one for each script.
    // Which of them applies depends on the language in the settings of the document.
    static string? ForScript(A.FontCollectionType? collection, string? language)
    {
        if (collection == null ||
            language == null ||
            ScriptOf(language) is not { } script)
        {
            return null;
        }

        return collection
            .Elements<A.SupplementalFont>()
            .FirstOrDefault(_ => _.Script?.Value == script)?
            .Typeface?
            .Value;
    }

    static string? ScriptOf(string language)
    {
        language = language.ToUpperInvariant();
        var separator = language.IndexOf('-', StringComparison.Ordinal);
        var name = separator < 0 ? language : language.Substring(0, separator);
        return name switch
        {
            "JA" => "Jpan",
            "KO" => "Hang",
            "ZH" => language is "ZH-TW" or "ZH-HK" or "ZH-MO" or "ZH-HANT" ? "Hant" : "Hans",
            "AR" or "FA" or "UR" or "PS" => "Arab",
            "HE" => "Hebr",
            "TH" => "Thai",
            "HI" or "MR" or "NE" or "SA" => "Deva",
            "BN" or "AS" => "Beng",
            "GU" => "Gujr",
            "KM" => "Khmr",
            "KN" => "Knda",
            "PA" => "Guru",
            "TA" => "Taml",
            "TE" => "Telu",
            "ML" => "Mlym",
            "OR" => "Orya",
            "SI" => "Sinh",
            "LO" => "Laoo",
            "VI" => "Viet",
            "UG" => "Uigh",
            "KA" => "Geor",
            _ => null
        };
    }

    void ReadColors(A.ColorScheme? scheme)
    {
        foreach (var name in colorNames)
        {
            var color = scheme?
                .Elements<A.Color2Type>()
                .FirstOrDefault(_ => _.LocalName == name);
            colors[name] = ValueOf(color) ?? OfficeColor(name);
        }

        // Read from a copy, because a mapping can exchange two of them.
        var unmapped = new Dictionary<string, string>(colors, StringComparer.Ordinal);
        foreach (var name in mappedNames)
        {
            var mapped = Mapping == null ? null : MappedTo(Mapping, name);
            var key = name switch
            {
                "t1" => "tx1",
                "t2" => "tx2",
                "hyperlink" => "hlink",
                "followedHyperlink" => "folHlink",
                _ => name
            };
            colors[key] = unmapped[mapped ?? DefaultMapping(key)];
        }
    }

    static string DefaultMapping(string name) =>
        name switch
        {
            "bg1" => "lt1",
            "tx1" => "dk1",
            "bg2" => "lt2",
            "tx2" => "dk2",
            _ => name
        };

    static string? MappedTo(W.ColorSchemeMapping mapping, string name)
    {
        var value = name switch
        {
            "bg1" => mapping.Background1,
            "t1" => mapping.Text1,
            "bg2" => mapping.Background2,
            "t2" => mapping.Text2,
            "accent1" => mapping.Accent1,
            "accent2" => mapping.Accent2,
            "accent3" => mapping.Accent3,
            "accent4" => mapping.Accent4,
            "accent5" => mapping.Accent5,
            "accent6" => mapping.Accent6,
            "hyperlink" => mapping.Hyperlink,
            _ => mapping.FollowedHyperlink
        };

        return value?.InnerText switch
        {
            "dark1" => "dk1",
            "light1" => "lt1",
            "dark2" => "dk2",
            "light2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            { Length: > 0 } accent when colorNames.Contains(accent) => accent,
            _ => null
        };
    }

    static string? ValueOf(A.Color2Type? color)
    {
        if (color?.RgbColorModelHex?.Val?.Value is { Length: 6 } value)
        {
            return value.ToUpperInvariant();
        }

        if (color?.SystemColor is not { } system)
        {
            return null;
        }

        if (system.LastColor?.Value is { Length: 6 } last)
        {
            return last.ToUpperInvariant();
        }

        return system.Val?.InnerText == "window" ? "FFFFFF" : "000000";
    }

    // What Word uses in a document without a theme: the one it gives new documents.
    static string OfficeColor(string name) =>
        name switch
        {
            "dk1" => "000000",
            "lt1" => "FFFFFF",
            "dk2" => "0E2841",
            "lt2" => "E8E8E8",
            "accent1" => "156082",
            "accent2" => "E97132",
            "accent3" => "196B24",
            "accent4" => "0F9ED5",
            "accent5" => "A02B93",
            "accent6" => "4EA72E",
            "hlink" => "467886",
            _ => "96607D"
        };
}
