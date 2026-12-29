using OfficeOpenXml.Office2013.Word;
using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Word 2013 added headings that are collapsed when a document is opened. The schema files have w15:collapsed, but not that
/// it is in w:pPr. So it was an unknown element there, and there was no property for it.
/// </summary>
public class CollapsedHeadingTests
{
    const string namespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\"";

    /// <summary>
    /// The elements were written by hand, and Word wrote them again.
    /// </summary>
    [Test]
    public async Task ReadsWhatWordWrites()
    {
        using var stream = GetStream(TestFiles.CollapsedHeadings);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        var styles = main.StyleDefinitionsPart!.Styles!;
        var numbering = main.NumberingDefinitionsPart!.Numbering!;

        foreach (var root in new OpenXmlElement[] {main.Document!, styles, numbering})
        {
            await Assert.That(root.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        }

        var paragraphs = main.Document!.Body!.Elements<Paragraph>()
            .Where(_ => _.ParagraphProperties is not null)
            .ToDictionary(_ => _.InnerText, _ => _.ParagraphProperties!);

        // Without a value, it is on
        await Assert.That(paragraphs["Collapsed"].DefaultCollapsed!.Val).IsNull();
        await Assert.That(paragraphs["Style is collapsed, this is not"].DefaultCollapsed!.Val!.Value).IsFalse();
        await Assert.That(paragraphs["In a list"].DefaultCollapsed).IsNull();

        // The properties that the paragraph had before a tracked change
        await Assert.That(paragraphs["Changed"].DefaultCollapsed).IsNull();
        await Assert.That(paragraphs["Changed"].ParagraphPropertiesChange!.ParagraphPropertiesExtended!.DefaultCollapsed).IsNotNull();

        await Assert.That(styles.Elements<Style>().Single(_ => _.StyleId == "Heading2").StyleParagraphProperties!.DefaultCollapsed).IsNotNull();
        await Assert.That(styles.Descendants<TableStyleProperties>().Single().StyleParagraphProperties!.DefaultCollapsed).IsNotNull();
        await Assert.That(numbering.Descendants<Level>().First().PreviousParagraphProperties!.DefaultCollapsed).IsNotNull();
    }

    [Test]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatWordSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.CollapsedHeadings);
        using var document = WordprocessingDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// Word writes it after w:divId and before w:cnfStyle.
    /// </summary>
    [Test]
    public async Task IsWhereWordWritesIt()
    {
        var properties = new ParagraphProperties
        {
            SectionProperties = new(),
            ParagraphMarkRunProperties = new(),
            ConditionalFormatStyle = new()
            {
                Val = "100000000000"
            },
            DefaultCollapsed = new(),
            DivId = new()
            {
                Val = "1"
            },
            OutlineLevel = new()
            {
                Val = 0
            },
        };

        await Assert.That(properties.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(
            ["outlineLvl", "divId", "collapsed", "cnfStyle", "rPr", "sectPr"],
            CollectionOrdering.Matching);

        var earlier = new ParagraphPropertiesExtended
        {
            ConditionalFormatStyle = new()
            {
                Val = "100000000000"
            },
            DefaultCollapsed = new(),
            DivId = new()
            {
                Val = "1"
            },
        };

        await Assert.That(earlier.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["divId", "collapsed", "cnfStyle"], CollectionOrdering.Matching);

        foreach (var element in new OpenXmlElement[] {properties, earlier})
        {
            await Assert.That(Validate(element)).IsEmpty();
        }
    }

    /// <summary>
    /// The others have no w:divId, so it is the last of their properties.
    /// </summary>
    [Test]
    public async Task IsAfterTheOutlineLevel()
    {
        var style = new StyleParagraphProperties
        {
            ParagraphPropertiesChange = new()
            {
                Id = "1",
                Author = "Author",
                ParagraphPropertiesExtended = new(),
            },
            DefaultCollapsed = new(),
            OutlineLevel = new()
            {
                Val = 0
            },
        };

        var level = new PreviousParagraphProperties
        {
            DefaultCollapsed = new(),
            OutlineLevel = new()
            {
                Val = 0
            },
        };

        var defaults = new ParagraphPropertiesBaseStyle
        {
            DefaultCollapsed = new(),
            OutlineLevel = new()
            {
                Val = 0
            },
        };

        await Assert.That(style.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["outlineLvl", "collapsed", "pPrChange"], CollectionOrdering.Matching);

        foreach (var element in new OpenXmlElement[] {style, level, defaults})
        {
            await Assert.That(element.ChildElements.Take(2).Select(_ => _.LocalName)).IsEquivalentTo(["outlineLvl", "collapsed"], CollectionOrdering.Matching);
            await Assert.That(Validate(element)).IsEmpty();
        }
    }

    [Test]
    public async Task ReadsTheDefaults()
    {
        var defaults = new DocDefaults(
            $"<w:docDefaults {namespaces}><w:pPrDefault><w:pPr><w:spacing w:after=\"160\"/><w15:collapsed/></w:pPr></w:pPrDefault></w:docDefaults>");

        await Assert.That(defaults.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.DefaultCollapsed).IsNotNull();
        await Assert.That(Validate(defaults)).IsEmpty();
    }

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Office2013)
            .Validate(element)
            .Select(_ => _.Description);
}
