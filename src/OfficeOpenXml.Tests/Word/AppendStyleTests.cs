using static AppendHelper;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// An appended document keeps its styles, and what its document has as defaults, or takes on those
/// of the existing one when that is asked for.
/// </summary>
public class AppendStyleTests
{
    // The same defaults in both, so that they don't change the styles.
    const string defaults =
        """
        <w:docDefaults>
          <w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault>
          <w:pPrDefault/>
        </w:docDefaults>
        """;

    const string normal = """<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>""";

    static string Heading(string color, string id = "Heading1") =>
        $"""
         <w:style w:type="paragraph" w:styleId="{id}">
           <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
           <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
           <w:rPr><w:color w:val="{color}"/></w:rPr>
         </w:style>
         """;

    static string Styled(string text, string id = "Heading1") =>
        Text(text, $"""<w:pStyle w:val="{id}"/>""");

    static readonly WAppendOptions useExisting = new()
    {
        Styles = WAppendStyles.UseExisting
    };

    [Test]
    public async Task AStyleThatIsTheSameIsUsed()
    {
        // What a style is called in the file, and how Word lists it, doesn't show in a document.
        var source = Create(
            Styled("Added", "berschrift1"),
            defaults + normal + Heading("FF0000", "berschrift1").Replace("""<w:next w:val="Normal"/>""", """<w:uiPriority w:val="9"/><w:qFormat/>"""));

        using var merged = Append(Create(Styled("Existing"), defaults + normal + Heading("FF0000")), source);

        await Assert.That(merged.StyleOf("Added")!.StyleId!.Value).IsEqualTo("Heading1");
        await Assert.That(merged.Styles.Count).IsEqualTo(2);
    }

    [Test]
    public async Task AStyleThatDiffersGetsANewName()
    {
        using var merged = Append(
            Create(Styled("Existing"), defaults + normal + Heading("FF0000")),
            Create(Styled("Added"), defaults + normal + Heading("0000FF")));

        await Assert.That(merged.StyleOf("Existing")!.StyleName!.Val!.Value).IsEqualTo("heading 1");
        await Assert.That(merged.StyleOf("Existing")!.StyleRunProperties!.Color!.Val!.Value).IsEqualTo("FF0000");

        var style = merged.StyleOf("Added")!;
        await Assert.That(style.StyleName!.Val!.Value).IsEqualTo("heading 1 (2)");
        await Assert.That(style.StyleRunProperties!.Color!.Val!.Value).IsEqualTo("0000FF");
        await Assert.That(style.CustomStyle!.Value).IsTrue();
        await Assert.That(style.NextParagraphStyle!.Val!.Value).IsEqualTo("Normal");
    }

    /// <summary>
    /// Word knows the level of a heading by the name of its style, and a copy has another one.
    /// </summary>
    [Test]
    public async Task ACopyOfAHeadingStaysAHeading()
    {
        const string outline = """<w:pPr><w:outlineLvl w:val="0"/></w:pPr>""";

        using var merged = Append(
            Create(Styled("Existing"), defaults + normal + Heading("FF0000").Replace(outline, "")),
            Create(Styled("Added"), defaults + normal + Heading("0000FF").Replace(outline, "")));

        await Assert.That(merged.StyleOf("Added")!.StyleParagraphProperties!.OutlineLevel!.Val!.Value).IsEqualTo(0);
    }

    [Test]
    public async Task ManyDocumentsWithTheSameStylesAddThemOnce()
    {
        var source = Create(Styled("Added"), defaults + normal + Heading("0000FF"));
        using var document = WDocument.OpenForAppend(Create(Styled("Existing"), defaults + normal + Heading("FF0000")));
        for (var i = 0; i < 5; i++)
        {
            using var view = WDocumentView.Open(source);
            document.Append(view);
        }

        // A third look gets a third name.
        using (var view = WDocumentView.Open(Create(Styled("Last"), defaults + normal + Heading("00FF00"))))
        {
            document.Append(view);
        }

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Styles.Select(_ => _.StyleName!.Val!.Value!)).IsEquivalentTo(
            ["Normal", "heading 1", "heading 1 (2)", "heading 1 (3)"],
            CollectionOrdering.Matching);
        await Assert.That(merged.StyleOf("Last")!.StyleName!.Val!.Value).IsEqualTo("heading 1 (3)");
    }

    [Test]
    public async Task OnlyStylesThatAreUsedAreAdded()
    {
        const string styles =
            """
            <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="Unused"/></w:style>
            <w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:basedOn w:val="Normal"/></w:style>
            <w:style w:type="paragraph" w:styleId="Used"><w:name w:val="Used"/><w:basedOn w:val="Base"/><w:link w:val="UsedChar"/></w:style>
            <w:style w:type="character" w:styleId="UsedChar"><w:name w:val="Used Char"/><w:link w:val="Used"/></w:style>
            <w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>
            """;
        var source = Create(
            Styled("Added", "Used") +
            """<w:p><w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>Bold</w:t></w:r></w:p>""",
            defaults + normal + styles);

        using var merged = Append(Create(Text("Existing"), defaults + normal), source);

        await Assert.That(merged.Styles.Select(_ => _.StyleName!.Val!.Value!).Order(StringComparer.Ordinal)).IsEquivalentTo(
            ["Base", "Normal", "Strong", "Used", "Used Char"],
            CollectionOrdering.Matching);
        await Assert.That(merged.StyleNamed("Used")!.LinkedStyle!.Val!.Value).IsEqualTo("UsedChar");
        await Assert.That(merged.StyleNamed("Used Char")!.LinkedStyle!.Val!.Value).IsEqualTo("Used");
    }

    /// <summary>
    /// Nearly every paragraph is in the default style without saying so.
    /// </summary>
    [Test]
    public async Task ParagraphsWithoutAStyleKeepTheDefaultOneOfTheirDocument()
    {
        var source = Create(
            Text("Added"),
            defaults + normal.Replace("</w:style>", """<w:rPr><w:i/></w:rPr></w:style>"""));

        using var merged = Append(Create(Text("Existing"), defaults + normal), source);

        await Assert.That(merged.StyleOf("Existing")).IsNull();
        await Assert.That(merged.StyleOf("Added")!.StyleName!.Val!.Value).IsEqualTo("Normal (2)");
        await Assert.That(merged.StyleOf("Added")!.Default).IsNull();
        await Assert.That(merged.StyleOf("Added")!.StyleRunProperties!.Italic).IsNotNull();
    }

    /// <summary>
    /// Word takes any style with the name for the default one, also for what was there before.
    /// </summary>
    [Test]
    public async Task AnExistingDocumentWithoutStylesDoesNotGetThoseOfTheOther()
    {
        var source = Create(
            Text("Added"),
            defaults + normal.Replace("</w:style>", """<w:rPr><w:i/></w:rPr></w:style>"""));

        using var merged = Append(Create(Text("Existing"), defaults), source);

        await Assert.That(merged.StyleNamed("Normal")!.Default!.Value).IsTrue();
        await Assert.That(merged.StyleNamed("Normal")!.StyleRunProperties?.Italic).IsNull();
        await Assert.That(merged.StyleOf("Added")!.StyleName!.Val!.Value).IsEqualTo("Normal (2)");
    }

    /// <summary>
    /// Word shows a paragraph with an unknown style in the default one. The existing document can
    /// define the style.
    /// </summary>
    [Test]
    public async Task AStyleThatIsNotDefinedDoesNotBecomeAnExistingOne()
    {
        using var merged = Append(
            Create(Styled("Existing"), defaults + normal + Heading("FF0000")),
            Create(Styled("Added"), defaults + normal));

        await Assert.That(merged.StyleOf("Added")).IsNull();
    }

    [Test]
    public async Task AnUnknownStyleOfTheExistingDocumentStaysUnknown()
    {
        using var merged = Append(
            Create(Styled("Existing"), defaults + normal),
            Create(Styled("Added"), defaults + normal + Heading("FF0000")));

        await Assert.That(merged.StyleOf("Existing")).IsNull();
        await Assert.That(merged.StyleOf("Added")!.StyleName!.Val!.Value).IsEqualTo("heading 1");
    }

    [Test]
    public async Task AnIdOfAnotherStyleIsNotUsedAgain()
    {
        using var merged = Append(
            Create(
                Styled("Existing", "Quote"),
                defaults + normal + """<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Citation"/></w:style>"""),
            Create(
                Styled("Added", "Quote"),
                defaults + normal + """<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/></w:style>"""));

        await Assert.That(merged.StyleOf("Existing")!.StyleName!.Val!.Value).IsEqualTo("Citation");
        await Assert.That(merged.StyleOf("Added")!.StyleName!.Val!.Value).IsEqualTo("Quote");
    }

    [Test]
    public async Task StylesThatAreBasedOnEachOtherDoNotLoop()
    {
        const string loop =
            """
            <w:style w:type="paragraph" w:styleId="One"><w:name w:val="One"/><w:basedOn w:val="Two"/></w:style>
            <w:style w:type="paragraph" w:styleId="Two"><w:name w:val="Two"/><w:basedOn w:val="One"/></w:style>
            """;

        using var merged = Append(
            Create(Text("Existing"), defaults + normal),
            Create(Styled("Added", "One"), defaults + normal + loop));

        await Assert.That(merged.StyleOf("Added")!.StyleName!.Val!.Value).IsEqualTo("One");
    }

    static string Defaults(string run, string paragraph) =>
        $"<w:docDefaults><w:rPrDefault><w:rPr>{run}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>{paragraph}</w:pPr></w:pPrDefault></w:docDefaults>";

    static string Font(string name, int size) =>
        $"""<w:rFonts w:ascii="{name}" w:hAnsi="{name}" w:eastAsia="{name}" w:cs="{name}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/>""";

    /// <summary>
    /// The font and spacing that a document has as its defaults are in no style, so they would be
    /// those of the existing one.
    /// </summary>
    [Test]
    public async Task DifferentDefaultsAreWrittenIntoTheStyles()
    {
        var existing = Create(
            Text("Existing"),
            Defaults(Font("Arial", 20).Replace("<w:sz ", "<w:b/><w:sz "), """<w:spacing w:after="160" w:line="276" w:lineRule="auto"/>""") + normal);
        var source = Create(
            Text("Added"),
            Defaults(Font("Georgia", 24), """<w:spacing w:before="40"/>""") + normal);

        using var merged = Append(existing, source);

        var style = merged.StyleOf("Added")!;
        var run = style.StyleRunProperties!;
        await Assert.That(run.RunFonts!.Ascii!.Value).IsEqualTo("Georgia");
        await Assert.That(run.FontSize!.Val!.Value).IsEqualTo("24");
        // What only the existing document has is turned off.
        await Assert.That(run.Bold!.Val!.Value).IsFalse();
        var spacing = style.StyleParagraphProperties!.SpacingBetweenLines!;
        await Assert.That(spacing.Before!.Value).IsEqualTo("40");
        await Assert.That(spacing.After!.Value).IsEqualTo("0");
        await Assert.That(spacing.Line!.Value).IsEqualTo("240");
        await Assert.That(merged.StyleOf("Existing")).IsNull();
        await Assert.That(merged.StyleNamed("Normal")!.StyleRunProperties).IsNull();
    }

    [Test]
    public async Task WhatAStyleStatesCountsForMoreThanTheDefaults()
    {
        using var merged = Append(
            Create(Text("Existing"), Defaults(Font("Arial", 20), "") + normal),
            Create(
                Text("Added"),
                Defaults(Font("Georgia", 24), "") + normal.Replace("</w:style>", """<w:rPr><w:sz w:val="30"/></w:rPr></w:style>""")));

        var run = merged.StyleOf("Added")!.StyleRunProperties!;
        await Assert.That(run.RunFonts!.Ascii!.Value).IsEqualTo("Georgia");
        await Assert.That(run.FontSize!.Val!.Value).IsEqualTo("30");
        await Assert.That(run.FontSizeComplexScript!.Val!.Value).IsEqualTo("24");
    }

    const string table =
        """
        <w:tbl>
          <w:tblPr>{0}</w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>
          <w:tr><w:tc><w:p><w:r><w:t>{1}</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p/>
        """;

    static string Table(string text, string properties = "") =>
        table.Replace("{0}", properties).Replace("{1}", text);

    /// <summary>
    /// The style of a paragraph counts for more than that of its table, and the defaults count for
    /// less. So in a table, the difference between the defaults is in the style of the table.
    /// </summary>
    [Test]
    public async Task InATableTheDefaultsAreInTheStyleOfTheTable()
    {
        const string grid =
            """
            <w:style w:type="table" w:styleId="Compact"><w:name w:val="Compact"/><w:pPr><w:spacing w:after="0"/></w:pPr></w:style>
            """;
        var existing = Create(Text("Existing"), Defaults(Font("Arial", 20), "") + normal);
        var source = Create(
            Table("Cell", """<w:tblStyle w:val="Compact"/>""") + Text("Added"),
            Defaults(Font("Georgia", 24), """<w:spacing w:after="200"/>""") + normal + grid);

        using var merged = Append(existing, source);

        await Assert.That(merged.StyleOf("Added")!.StyleParagraphProperties!.SpacingBetweenLines!.After!.Value).IsEqualTo("200");
        await Assert.That(merged.StyleOf("Cell")?.StyleParagraphProperties?.SpacingBetweenLines).IsNull();
        await Assert.That(merged.StyleOf("Cell")?.StyleRunProperties).IsNull();
        var style = merged.Style(merged.Body.Descendants<W.TableStyle>().Single().Val)!;
        await Assert.That(style.StyleParagraphProperties!.SpacingBetweenLines!.After!.Value).IsEqualTo("0");
        await Assert.That(style.StyleRunProperties!.RunFonts!.Ascii!.Value).IsEqualTo("Georgia");
    }

    const string tableNormal =
        """
        <w:style w:type="table" w:default="1" w:styleId="TableNormal">
          <w:name w:val="Normal Table"/>
          <w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
        </w:style>
        """;

    /// <summary>
    /// A table without a style has less room at the sides when its document has no style for that.
    /// </summary>
    [Test]
    public async Task ATableWithoutAStyleKeepsItsPadding()
    {
        using var merged = Append(
            Create(Table("Existing"), defaults + normal),
            Create(Table("Added"), defaults + normal + tableNormal));

        var tables = merged.Body.Elements<W.Table>().ToList();
        await Assert.That(tables[0].GetFirstChild<W.TableProperties>()!.TableStyle).IsNull();
        // Word ignores what a document says about Normal Table, so it can't have this name. It would
        // also apply to the table that was there.
        var style = merged.Style(tables[1].GetFirstChild<W.TableProperties>()!.TableStyle!.Val)!;
        await Assert.That(style.StyleName!.Val!.Value).IsEqualTo("Normal Table (2)");
        await Assert.That(style.Default).IsNull();
        await Assert.That(style.StyleTableProperties!.TableCellMarginDefault!.StartMargin!.Width!.Value).IsEqualTo("108");
    }

    [Test]
    public async Task ATableWithoutAStyleStaysWithoutOneWhenTheDefaultsAreTheSame()
    {
        using var merged = Append(
            Create(Table("Existing"), defaults + normal + tableNormal),
            Create(Table("Added"), defaults + normal + tableNormal));

        await Assert.That(merged.Body.Descendants<W.TableStyle>()).IsEmpty();
        await Assert.That(merged.Styles.Count).IsEqualTo(2);
    }

    [Test]
    public async Task TheExistingStylesCanBeUsed()
    {
        const string own = """<w:style w:type="paragraph" w:styleId="Own"><w:name w:val="Own"/><w:basedOn w:val="Heading1"/></w:style>""";
        var source = Create(
            Styled("Heading") + Styled("Own text", "Own") + Text("Plain"),
            Defaults(Font("Georgia", 24), """<w:spacing w:after="200"/>""") + normal + Heading("0000FF") + own);

        using var merged = Append(
            Create(Styled("Existing"), defaults + normal + Heading("FF0000", "Titel1")),
            source,
            useExisting);

        await Assert.That(merged.StyleOf("Heading")!.StyleId!.Value).IsEqualTo("Titel1");
        await Assert.That(merged.StyleOf("Plain")?.Default?.Value ?? true).IsTrue();
        // A style that is missing is added as it is, based on the existing one.
        await Assert.That(merged.StyleOf("Own text")!.BasedOn!.Val!.Value).IsEqualTo("Titel1");
        await Assert.That(merged.Styles.Select(_ => _.StyleName!.Val!.Value!)).IsEquivalentTo(
            ["Normal", "heading 1", "Own"],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task ANewDocumentGetsTheLookOfTheAppendedOne()
    {
        using var merged = AppendToNew(
            Create(Styled("Added"), Defaults(Font("Georgia", 24), "") + normal + Heading("0000FF")));

        var style = merged.StyleOf("Added")!;
        await Assert.That(style.StyleRunProperties!.Color!.Val!.Value).IsEqualTo("0000FF");
        var parent = merged.Style(style.BasedOn!.Val)!;
        await Assert.That(parent.StyleRunProperties!.RunFonts!.Ascii!.Value).IsEqualTo("Georgia");
        // Word.Create has 8pt after, and the appended document none.
        await Assert.That(parent.StyleParagraphProperties!.SpacingBetweenLines!.After!.Value).IsEqualTo("0");
    }

    /// <summary>
    /// A size in characters is as wide as the default text of the document.
    /// </summary>
    [Test]
    public async Task IndentsInCharactersKeepTheirWidth()
    {
        using var merged = Append(
            Create(Text("Existing"), Defaults(Font("Arial", 20), "") + normal),
            Create(
                Text("Added", """<w:ind w:left="480" w:leftChars="200"/>"""),
                Defaults(Font("Georgia", 24), "") + normal));

        var indentation = merged.Paragraph("Added").ParagraphProperties!.Indentation!;
        // Two characters of 12pt are 2.4 of 10pt.
        await Assert.That(indentation.LeftChars!.Value).IsEqualTo(240);
    }
}
