using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Many lengths in Word can have a unit in the standard, such as 72pt, and Word writes one in strict documents. Some of
/// these attributes are a whole number of twips in the schema files, and had no value then. <c>SchemaCorrections</c> in the
/// generator marks them.
/// </summary>
public class LengthTests
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Test]
    [Arguments("36pt", 720)]
    [Arguments("467.50pt", 9350)]
    [Arguments("0pt", 0)]
    [Arguments("-72.15pt", -1443)]
    [Arguments("1in", 1440)]
    [Arguments("2.54cm", 1440)]
    [Arguments("1cm", 567)]
    [Arguments("25.4mm", 1440)]
    [Arguments("6pc", 1440)]
    [Arguments("6pi", 1440)]
    [Arguments("0.02pt", 0)]
    [Arguments("-0.02pt", 0)]
    [Arguments("0.025pt", 1)]
    [Arguments("-0.025pt", -1)]
    [Arguments("720", 720)]
    [Arguments("-720", -720)]
    public async Task ReadsTwips(string text, int expected)
    {
        var tab = Tab(text);
        await Assert.That(tab.Position!.HasValue).IsTrue();
        await Assert.That(tab.Position.Value).IsEqualTo(expected);

        // Without asking for HasValue first
        await Assert.That(Tab(text).Position!.Value).IsEqualTo(expected);
    }

    [Test]
    [Arguments("pt")]
    [Arguments("abcpt")]
    [Arguments("72px")]
    [Arguments("72PT")]
    [Arguments("72 pt")]
    [Arguments("1e3pt")]
    [Arguments("1,000pt")]
    [Arguments("99999999999999999999999999999999pt")]
    public async Task OtherTextHasNoValue(string text)
    {
        var position = Tab(text).Position!;

        await Assert.That(position.HasValue).IsFalse();
        Assert.ThrowsExactly<FormatException>(() => _ = position.Value);
        await Assert.That(position.InnerText).IsEqualTo(text);
    }

    /// <summary>
    /// The attributes have different types, and each has its own limits.
    /// </summary>
    [Test]
    public async Task LengthsThatDoNotFitHaveNoValue()
    {
        var size = InSection<PageSize>("""<w:pgSz w:w="-72pt" w:h="72pt"/>""");
        await Assert.That(size.Width!.HasValue).IsFalse();
        await Assert.That(size.Height!.Value).IsEqualTo(1440u);

        var tab = InSettings<DefaultTabStop>("""<w:defaultTabStop w:val="1638.35pt"/>""");
        await Assert.That(tab.Val!.Value).IsEqualTo(short.MaxValue);

        tab = InSettings<DefaultTabStop>("""<w:defaultTabStop w:val="1638.4pt"/>""");
        await Assert.That(tab.Val!.HasValue).IsFalse();
        Assert.ThrowsExactly<OverflowException>(() => _ = tab.Val.Value);
    }

    /// <summary>
    /// The number of pages has the same type as the default tab stop in the schema files.
    /// </summary>
    [Test]
    public async Task OtherNumbersCanNotHaveAUnit()
    {
        var pages = InSettings<BookFoldPrintingSheets>("""<w:bookFoldPrintingSheets w:val="72pt"/>""");
        await Assert.That(pages.Val!.HasValue).IsFalse();

        var size = InSection<PageSize>("""<w:pgSz w:code="72pt"/>""");
        await Assert.That(size.Code!.HasValue).IsFalse();

        await Assert.That(new Int32Value
        {
            InnerText = "72pt"
        }.HasValue).IsFalse();
    }

    [Test]
    public async Task TextStaysUntilTheValueIsSet()
    {
        var margin = InSection<PageMargin>("""<w:pgMar w:top="1in" w:left="2.54cm"/>""");

        await Assert.That(margin.Top!.Value).IsEqualTo(1440);
        await Assert.That(margin.Left!.Value).IsEqualTo(1440u);
        await Assert.That(margin.Top.InnerText).IsEqualTo("1in");
        await Assert.That(margin.OuterXml).Contains("w:top=\"1in\"");

        margin.Top.Value += 20;
        await Assert.That(margin.OuterXml).Contains("w:top=\"1460\"");
        await Assert.That(margin.OuterXml).Contains("w:left=\"2.54cm\"");

        // It still is the value of a length
        margin.Top.InnerText = "1in";
        await Assert.That(margin.Top.Value).IsEqualTo(1440);
    }

    [Test]
    public async Task CopiesReadTheUnitToo()
    {
        var size = InSection<PageSize>("""<w:pgSz w:w="612pt" w:h="792pt"/>""");

        // Before and after the value is created
        await Assert.That(((PageSize) size.CloneNode(true)).Width!.Value).IsEqualTo(12240u);
        await Assert.That(size.Width!.InnerText).IsEqualTo("612pt");
        await Assert.That(((PageSize) size.CloneNode(true)).Width!.Value).IsEqualTo(12240u);

        await Assert.That(new UInt32Value(size.Height!).Value).IsEqualTo(15840u);
        await Assert.That(((UInt32Value) size.Height!.Clone()).Value).IsEqualTo(15840u);

        // A value that was created without its attribute
        size.Width = new()
        {
            InnerText = "100pt"
        };
        await Assert.That(size.Width.Value).IsEqualTo(2000u);
    }

    /// <summary>
    /// As for the lengths that are strings, such as those of <see cref="Indentation"/>, a unit is valid since Office 2010.
    /// The limits of the number are the same with one.
    /// </summary>
    [Test]
    [Arguments("72pt", FileFormatVersions.Office2007, 1)]
    [Arguments("72pt", FileFormatVersions.Office2010, 0)]
    [Arguments("72pt", FileFormatVersions.Microsoft365, 0)]
    [Arguments("-72.15pt", FileFormatVersions.Microsoft365, 0)]
    [Arguments("1440", FileFormatVersions.Office2007, 0)]
    [Arguments("1584pt", FileFormatVersions.Microsoft365, 0)]
    [Arguments("1584.05pt", FileFormatVersions.Microsoft365, 1)]
    [Arguments("+72pt", FileFormatVersions.Microsoft365, 1)]
    [Arguments(".5in", FileFormatVersions.Microsoft365, 1)]
    [Arguments("72px", FileFormatVersions.Microsoft365, 1)]
    public async Task Validates(string text, FileFormatVersions version, int errors)
    {
        var found = new OpenXmlValidator(version).Validate(Tab(text)).ToList();

        await Assert.That(found).Count().IsEqualTo(errors);
        await Assert.That(found.All(_ => _.Id == "Sch_AttributeValueDataTypeDetailed")).IsTrue();
    }

    /// <summary>
    /// The document has nearly all of the attributes, and each has a different length.
    /// </summary>
    [Test]
    public async Task ReadsTheLengthsOfAStrictDocument()
    {
        using var stream = GetStream(TestFiles.StrictLengths);
        using var document = WordprocessingDocument.Open(stream, false);

        var part = document.MainDocumentPart!;
        var body = part.Document!.Body!;

        var margin = Single<PageMargin>();
        await Assert.That(margin.Top!.InnerText).IsEqualTo("72.05pt");
        await Assert.That(margin.Top.Value).IsEqualTo(1441);
        await Assert.That(margin.Right!.Value).IsEqualTo(1442u);
        await Assert.That(margin.Bottom!.Value).IsEqualTo(-1443);
        await Assert.That(margin.Left!.Value).IsEqualTo(1444u);
        await Assert.That(margin.Header!.Value).IsEqualTo(719u);
        await Assert.That(margin.Footer!.Value).IsEqualTo(721u);
        await Assert.That(margin.Gutter!.Value).IsEqualTo(5u);

        await Assert.That(Single<PageSize>().Width!.Value).IsEqualTo(12241u);
        await Assert.That(Single<PageSize>().Height!.Value).IsEqualTo(15841u);
        await Assert.That(Single<FrameProperties>().Height!.Value).IsEqualTo(721u);
        await Assert.That(body.Descendants<FitText>().Select(_ => _.Val!.Value).Distinct()).IsEquivalentTo([1201u], CollectionOrdering.Matching);
        await Assert.That(Single<TableIndentation>().Width!.Value).IsEqualTo(721);
        await Assert.That(body.Descendants<TabStop>().Select(_ => _.Position!.Value)).IsEquivalentTo([1445, 9351], CollectionOrdering.Matching);
        await Assert.That(part.DocumentSettingsPart!.Settings!.GetFirstChild<DefaultTabStop>()!.Val!.Value).IsEqualTo((short) 725);

        // Word writes these without a unit
        await Assert.That(Single<TablePositionProperties>().TablePositionX!.Value).IsEqualTo(3001);
        await Assert.That(Single<TableRowHeight>().Val!.Value).IsEqualTo(701u);

        // The theme has percentages, which are still reported
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document)
            .Where(_ => _.Part is not ThemePart)
            .Where(_ => _.Id == "Sch_AttributeValueDataTypeDetailed")
            .Select(_ => _.Description)).IsEmpty();

        T Single<T>()
            where T : OpenXmlElement =>
            body.Descendants<T>().Single();
    }

    /// <summary>
    /// The attributes that have no unit in the document above, or aren't in it.
    /// </summary>
    [Test]
    public async Task ReadsTheOtherLengths()
    {
        var properties = new TableProperties(
            $"""
             <w:tblPr xmlns:w="{main}">
               <w:tblpPr w:leftFromText="1pt" w:rightFromText="2pt" w:topFromText="3pt" w:bottomFromText="4pt" w:tblpX="5pt" w:tblpY="-6pt"/>
               <w:tblCellMar><w:left w:w="5.4pt" w:type="dxa"/><w:right w:w="0.1in" w:type="dxa"/></w:tblCellMar>
             </w:tblPr>
             """);

        var position = properties.TablePositionProperties!;
        await Assert.That(position.LeftFromText!.Value).IsEqualTo((short) 20);
        await Assert.That(position.RightFromText!.Value).IsEqualTo((short) 40);
        await Assert.That(position.TopFromText!.Value).IsEqualTo((short) 60);
        await Assert.That(position.BottomFromText!.Value).IsEqualTo((short) 80);
        await Assert.That(position.TablePositionX!.Value).IsEqualTo(100);
        await Assert.That(position.TablePositionY!.Value).IsEqualTo(-120);

        var margins = properties.TableCellMarginDefault!;
        await Assert.That(margins.TableCellLeftMargin!.Width!.Value).IsEqualTo((short) 108);
        await Assert.That(margins.TableCellRightMargin!.Width!.Value).IsEqualTo((short) 144);

        var row = new TableRowProperties($"""<w:trPr xmlns:w="{main}"><w:trHeight w:val="7pt"/></w:trPr>""");
        await Assert.That(row.GetFirstChild<TableRowHeight>()!.Val!.Value).IsEqualTo(140u);
    }

    /// <summary>
    /// The schema files only allow a percentage for the width of a table or a cell, a margin and the space between cells. The
    /// standard also allows a unit, as for the other lengths.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task WidthsCanHaveAUnit(FileFormatVersions version)
    {
        foreach (var valid in new[] {"5000", "-5000", "50%", "50.5%", "468pt", "467.50pt", "-5.4pt", "1in", "2.54cm", "25.4mm", "6pc", "6pi"})
        {
            await Assert.That(Validate(new TableWidth {Width = valid}, version)).IsEmpty();
            await Assert.That(Validate(new TopMargin {Width = valid}, version)).IsEmpty();
        }

        foreach (var invalid in new[] {"", "pt", "72px", "72 pt", "72PT", "1,000pt", "auto"})
        {
            await Assert.That(Validate(new TableWidth {Width = invalid}, version)).IsEquivalentTo(["Sch_AttributeUnionFailedEx"]);
        }
    }

    /// <summary>
    /// Word 2007 can't open strict documents, so only a number is valid there.
    /// </summary>
    [Test]
    public async Task WidthsForOffice2007AreNumbers()
    {
        await Assert.That(Validate(new TableWidth {Width = "5000"}, FileFormatVersions.Office2007)).IsEmpty();
        await Assert.That(Validate(new TableWidth {Width = "468pt"}, FileFormatVersions.Office2007)).IsEquivalentTo(["Sch_AttributeValueDataTypeDetailed"]);
    }

    /// <summary>
    /// Word writes a unit in the width of every table and cell of a strict document.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task WidthsInStrictDocumentsAreValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.Strict01);
        using var document = WordprocessingDocument.Open(stream, false);

        await Assert.That(document.MainDocumentPart!.Document!.Descendants<TableCellWidth>().Any(_ => _.Width!.Value!.EndsWith("pt"))).IsTrue();

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Where(_ => _.Node is TableWidthType)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    static IEnumerable<string> Validate(OpenXmlElement element, FileFormatVersions version) =>
        new OpenXmlValidator(version)
            .Validate(element)
            .Select(_ => _.Id!);

    static TabStop Tab(string position) =>
        new Tabs($"""<w:tabs xmlns:w="{main}"><w:tab w:val="left" w:pos="{position}"/></w:tabs>""").GetFirstChild<TabStop>()!;

    static T InSection<T>(string xml)
        where T : OpenXmlElement =>
        new SectionProperties($"""<w:sectPr xmlns:w="{main}">{xml}</w:sectPr>""").GetFirstChild<T>()!;

    static T InSettings<T>(string xml)
        where T : OpenXmlElement =>
        new Settings($"""<w:settings xmlns:w="{main}">{xml}</w:settings>""").GetFirstChild<T>()!;
}
