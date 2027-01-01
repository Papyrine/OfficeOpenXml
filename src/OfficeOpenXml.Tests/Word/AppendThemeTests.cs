using static AppendHelper;
using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// A document has one theme, so what an appended one took from its own is written as the font or
/// colour that it stood for.
/// </summary>
public class AppendThemeTests
{
    static void AddTheme(MainDocumentPart main, string accent, string body) =>
        main.AddNewPart<ThemePart>().Theme = new(
            $"""
             <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test">
               <a:themeElements>
                 <a:clrScheme name="Test">
                   <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
                   <a:dk2><a:srgbClr val="111111"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
                   <a:accent1><a:srgbClr val="{accent}"/></a:accent1><a:accent2><a:srgbClr val="202020"/></a:accent2>
                   <a:accent3><a:srgbClr val="303030"/></a:accent3><a:accent4><a:srgbClr val="404040"/></a:accent4>
                   <a:accent5><a:srgbClr val="505050"/></a:accent5><a:accent6><a:srgbClr val="606060"/></a:accent6>
                   <a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="FF00FF"/></a:folHlink>
                 </a:clrScheme>
                 <a:fontScheme name="Test">
                   <a:majorFont><a:latin typeface="{body} Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
                   <a:minorFont><a:latin typeface="{body}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
                 </a:fontScheme>
                 <a:fmtScheme name="Test">
                   <a:fillStyleLst>{string.Concat(Enumerable.Repeat(fill, 3))}</a:fillStyleLst>
                   <a:lnStyleLst>{string.Concat(Enumerable.Repeat($"<a:ln>{fill}</a:ln>", 3))}</a:lnStyleLst>
                   <a:effectStyleLst>{string.Concat(Enumerable.Repeat("<a:effectStyle><a:effectLst/></a:effectStyle>", 3))}</a:effectStyleLst>
                   <a:bgFillStyleLst>{string.Concat(Enumerable.Repeat(fill, 3))}</a:bgFillStyleLst>
                 </a:fmtScheme>
               </a:themeElements>
             </a:theme>
             """);

    const string fill = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>""";

    const string themed =
        """
        <w:p><w:r>
          <w:rPr>
            <w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="majorHAnsi"/>
            <w:color w:val="FF0000" w:themeColor="accent1"/>
          </w:rPr>
          <w:t>Added</w:t>
        </w:r></w:p>
        """;

    static byte[] Document(string body, string accent, string font, Action<MainDocumentPart>? parts = null) =>
        Create(
            body,
            parts: main =>
            {
                AddTheme(main, accent, font);
                parts?.Invoke(main);
            });

    static W.RunProperties Properties(MergedDocument merged) =>
        merged.Paragraph("Added").Descendants<W.RunProperties>().First();

    [Test]
    public async Task AReferenceToADifferentThemeIsWrittenOut()
    {
        using var merged = Append(
            Document(Text("Existing"), "AA0000", "Arial"),
            Document(themed, "00BB00", "Georgia"));

        var fonts = Properties(merged).RunFonts!;
        await Assert.That(fonts.Ascii!.Value).IsEqualTo("Georgia");
        await Assert.That(fonts.HighAnsi!.Value).IsEqualTo("Georgia Light");
        await Assert.That(fonts.AsciiTheme).IsNull();
        await Assert.That(fonts.HighAnsiTheme).IsNull();
        var color = Properties(merged).Color!;
        // The value beside the reference can be out of date. Word uses the theme.
        await Assert.That(color.Val!.Value).IsEqualTo("00BB00");
        await Assert.That(color.ThemeColor).IsNull();
    }

    /// <summary>
    /// A reference that means the same still follows the theme when somebody changes that.
    /// </summary>
    [Test]
    public async Task AReferenceToTheSameThemeIsKept()
    {
        using var merged = Append(
            Document(Text("Existing"), "00BB00", "Georgia"),
            Document(themed, "00BB00", "Georgia"));

        await Assert.That(Properties(merged).RunFonts!.AsciiTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorHighAnsi);
        await Assert.That(Properties(merged).Color!.ThemeColor!.Value).IsEqualTo(W.ThemeColorValues.Accent1);
    }

    [Test]
    public async Task FontsAndColorsAreDecidedSeparately()
    {
        using var merged = Append(
            Document(Text("Existing"), "00BB00", "Arial"),
            Document(themed, "00BB00", "Georgia"));

        await Assert.That(Properties(merged).RunFonts!.Ascii!.Value).IsEqualTo("Georgia");
        await Assert.That(Properties(merged).Color!.ThemeColor!.Value).IsEqualTo(W.ThemeColorValues.Accent1);
    }

    [Test]
    public async Task AShadeOfAColorIsWorkedOut()
    {
        using var merged = Append(
            Document(Text("Existing"), "AA0000", "Arial"),
            Document(themed.Replace("""w:themeColor="accent1"/>""", """w:themeColor="accent1" w:themeShade="80"/>"""), "008000", "Arial"));

        // Half as light.
        await Assert.That(Properties(merged).Color!.Val!.Value).IsEqualTo("004000");
        await Assert.That(Properties(merged).Color!.ThemeShade).IsNull();
    }

    [Test]
    public async Task WithTheExistingStylesTheThemeIsTheExistingOne()
    {
        using var merged = Append(
            Document(Text("Existing"), "AA0000", "Arial"),
            Document(themed, "00BB00", "Georgia"),
            new()
            {
                Styles = WAppendStyles.UseExisting
            });

        await Assert.That(Properties(merged).RunFonts!.AsciiTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorHighAnsi);
        await Assert.That(Properties(merged).Color!.ThemeColor!.Value).IsEqualTo(W.ThemeColorValues.Accent1);
    }

    /// <summary>
    /// Word knows the font of a document that states none and has no theme. Other programs don't.
    /// </summary>
    [Test]
    public async Task WithoutAThemeTheDefaultFontIsNamed()
    {
        using var merged = AppendToNew(Create(Text("Added")));

        var fonts = merged.StyleOf("Added")!.StyleRunProperties!.RunFonts!;
        await Assert.That(fonts.Ascii!.Value).IsEqualTo("Aptos");
        await Assert.That(fonts.AsciiTheme).IsNull();
    }

    [Test]
    public async Task ADrawingKeepsItsColors()
    {
        const string drawing =
            """
            <w:p><w:r><w:t>Added</w:t></w:r><w:r><w:drawing><wp:inline>
              <wp:extent cx="1000" cy="1000"/><wp:docPr id="1" name="Shape"/>
              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                  <wps:cNvSpPr/>
                  <wps:spPr><a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill></wps:spPr>
                  <wps:bodyPr/>
                </wps:wsp>
              </a:graphicData></a:graphic>
            </wp:inline></w:drawing></w:r></w:p>
            """;

        using var merged = Append(
            Document(Text("Existing"), "AA0000", "Arial"),
            Document(drawing, "00BB00", "Arial"));

        var color = merged.Body.Descendants<A.SolidFill>().Single().RgbColorModelHex!;
        await Assert.That(color.Val!.Value).IsEqualTo("00BB00");
        // What is done to the colour stays.
        await Assert.That(color.GetFirstChild<A.Alpha>()!.Val!.Value).IsEqualTo(50000);
    }

    /// <summary>
    /// A chart is a part of its own, and can have a theme of its own.
    /// </summary>
    [Test]
    public async Task AChartKeepsTheThemeOfItsDocument()
    {
        using var merged = Append(
            Document(Text("Existing"), "AA0000", "Arial"),
            Document(
                AppendPartTests.ChartParagraph,
                "00BB00",
                "Georgia",
                AppendPartTests.AddChart));

        var chart = merged.Main.ChartParts.Single();
        var theme = chart.ThemeOverridePart!.ThemeOverride!;
        await Assert.That(theme.ColorScheme!.Accent1Color!.RgbColorModelHex!.Val!.Value).IsEqualTo("00BB00");
        await Assert.That(theme.FontScheme!.MinorFont!.LatinFont!.Typeface!.Value).IsEqualTo("Georgia");
        await Assert.That(chart.ChartSpace!.Descendants<C.BarChart>().Count()).IsEqualTo(1);
    }

    static void AddFont(MainDocumentPart main, string name, string more, byte content)
    {
        var part = main.FontTablePart ?? main.AddNewPart<FontTablePart>();
        part.Fonts ??= new();
        if (content > 0)
        {
            using var stream = new MemoryStream([content, 1, 2, 3]);
            part.AddFontPart(FontPartType.FontOdttf, $"font{content}").FeedData(stream);
            more += $$"""<w:embedRegular r:id="font{{content}}" w:fontKey="{11111111-1111-1111-1111-111111111111}"/>""";
        }

        part.Fonts.AppendChild(new W.Font(Root("w:font", more).Replace("<w:font ", $"""<w:font w:name="{name}" """)));
    }

    [Test]
    public async Task FontsThatTheExistingDocumentDoesNotKnowAreAdded()
    {
        using var merged = Append(
            Create(Text("Existing"), parts: _ => AddFont(_, "Shared", """<w:pitch w:val="fixed"/>""", 0)),
            Create(
                Text("Added"),
                parts: main =>
                {
                    AddFont(main, "Shared", """<w:pitch w:val="variable"/>""", 7);
                    AddFont(main, "Own", """<w:pitch w:val="variable"/>""", 8);
                }));

        var part = merged.Main.FontTablePart!;
        var fonts = part.Fonts!.Elements<W.Font>().ToList();
        await Assert.That(fonts.Select(_ => _.Name!.Value!)).IsEquivalentTo(["Shared", "Own"], CollectionOrdering.Matching);
        await Assert.That(fonts[0].GetFirstChild<W.Pitch>()!.Val!.Value).IsEqualTo(W.FontPitchValues.Fixed);
        for (var i = 0; i < fonts.Count; i++)
        {
            // An embedded font is added to what is known already.
            using var stream = part.GetPartById(fonts[i].GetFirstChild<W.EmbedRegularFont>()!.Id!.Value!).GetStream();
            await Assert.That(stream.ReadByte()).IsEqualTo(7 + i);
        }
    }
}
