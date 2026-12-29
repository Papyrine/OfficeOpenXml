using OfficeOpenXml.Word;
using OfficeOpenXml.Wordprocessing;
using Math = OfficeOpenXml.Math;
using Paragraph = OfficeOpenXml.Wordprocessing.Paragraph;
using Run = OfficeOpenXml.Wordprocessing.Run;

/// <summary>
/// Word 2003 and 2007 wrote smart tags around names, places and dates. Word 16.0 doesn't add them, but keeps the ones a
/// document has. The schema files don't have them, so they were unknown elements, and so was the text in them.
/// </summary>
public class SmartTagTests
{
    const string office = "urn:schemas-microsoft-com:office:smarttags";

    [Test]
    public async Task HasClassesForAllOfADocument()
    {
        using var stream = GetStream(TestFiles.SmartTags);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        var body = main.Document!.Body!;
        var settings = main.DocumentSettingsPart!.Settings!;
        var webSettings = main.WebSettingsPart!.WebSettings!;

        await Assert.That(body.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        await Assert.That(settings.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        await Assert.That(webSettings.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        await Assert.That(body.Elements<Paragraph>().Select(_ => string.Concat(_.Descendants<Run>().Select(run => run.InnerText)))).IsEquivalentTo(
            ["before Paris after", "on May 2004", "Ann", "inside", "inserted"],
            CollectionOrdering.Matching);
        await Assert.That(body.Descendants<SmartTagRun>().Select(_ => $"{_.Element?.Value}: {_.InnerText}")).IsEquivalentTo(
            ["City: Paris", "place: Paris", "date: May 2004", "place: inside", "place: inserted"],
            CollectionOrdering.Matching);
        await Assert.That(body.Descendants<SmartTagRun>().Select(_ => _.Uri!.Value!).Distinct()).IsEquivalentTo([office]);

        var properties = body.Descendants<SmartTagRun>().Single(_ => _.Element?.Value == "date").SmartTagProperties!;
        await Assert.That(properties.Elements<CustomXmlAttribute>().Select(_ => $"{_.Name?.Value}={_.Val?.Value}")).IsEquivalentTo(
            ["Month=5", "Year=2004"],
            CollectionOrdering.Matching);

        await Assert.That(settings.Elements<SmartTagType>().Select(_ => $"{_.SmartTagNamespace?.Value} {_.Name?.Value}")).IsEquivalentTo(
            [$"{office} date", $"{office} place", $"{office} City"],
            CollectionOrdering.Matching);
        await Assert.That(webSettings.SaveSmartTagsAsXml!.Val).IsNull();
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.SmartTags);
        using var document = WordprocessingDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// The text was missing here as well.
    /// </summary>
    [Test]
    public async Task ViewsHaveTheText()
    {
        using var stream = GetStream(TestFiles.SmartTags);
        using var document = DocumentView.Open(stream);

        await Assert.That(document.Body.Paragraphs.Select(_ => _.Text)).IsEquivalentTo(
            ["before Paris after", "on May 2004", "Ann", "inside", "inserted"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// They can be in each element that can have the content control of a run.
    /// </summary>
    [Test]
    [Arguments(typeof(Paragraph))]
    [Arguments(typeof(Hyperlink))]
    [Arguments(typeof(SimpleField))]
    [Arguments(typeof(CustomXmlRun))]
    [Arguments(typeof(SdtContentRun))]
    [Arguments(typeof(BidirectionalOverride))]
    [Arguments(typeof(BidirectionalEmbedding))]
    [Arguments(typeof(InsertedRun))]
    [Arguments(typeof(DeletedRun))]
    [Arguments(typeof(MoveFromRun))]
    [Arguments(typeof(MoveToRun))]
    [Arguments(typeof(SmartTagRun))]
    [Arguments(typeof(OfficeOpenXml.Office2010.Word.RunConflictInsertion))]
    [Arguments(typeof(Math.OfficeMath))]
    [Arguments(typeof(Math.Base))]
    [Arguments(typeof(Math.Numerator))]
    public async Task CanBeInElementsWithRuns(Type type)
    {
        var parent = (OpenXmlCompositeElement) Activator.CreateInstance(type)!;
        parent.InnerXml = $"""<w:smartTag w:uri="{office}" w:element="City" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>Paris</w:t></w:r></w:smartTag>""";

        await Assert.That(parent.FirstChild).IsTypeOf<SmartTagRun>();
        await Assert.That(parent.Descendants<Run>().Single().InnerText).IsEqualTo("Paris");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(parent).Where(_ => _.Description.Contains("smartTag"))).IsEmpty();
    }

    /// <summary>
    /// With this one, Word leaves out the smart tags when it saves. It has to be at its place, between the others.
    /// </summary>
    [Test]
    public async Task SettingsAreAddedInOrder()
    {
        var settings = new Settings();

        settings.AddChild(new DecimalSymbol {Val = "."});
        settings.AddChild(new DoNotEmbedSmartTags());
        settings.AddChild(new ShapeDefaults());
        settings.AddChild(new SmartTagType {SmartTagNamespace = office, Name = "City", Url = "http://example.com"});
        settings.AddChild(new ReadModeInkLockDown {Width = 1, Height = 1, FontSize = "100"});

        await Assert.That(settings.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(
            ["readModeInkLockDown", "smartTagType", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol"],
            CollectionOrdering.Matching);
        await Assert.That(new OpenXmlValidator().Validate(settings).Select(_ => _.Description)).IsEmpty();
    }

    [Test]
    public async Task NameIsRequired()
    {
        var tag = new SmartTagRun(new Run());

        await Assert.That(new OpenXmlValidator().Validate(tag).Select(_ => _.Id)).IsEquivalentTo(["Sch_MissRequiredAttribute"]);

        tag.Element = "not a name";

        await Assert.That(new OpenXmlValidator().Validate(tag).Select(_ => _.Id)).IsEquivalentTo(["Sch_AttributeValueDataTypeDetailed"]);
    }
}
