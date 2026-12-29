using OfficeOpenXml.Drawing;

/// <summary>
/// The anchor of text can be just and dist in the standard, and PowerPoint reads and writes both. The schema files don't
/// have them. <c>SchemaCorrections</c> in the generator adds them. Without that, the anchor had no value.
/// </summary>
public class TextAnchorTests
{
    const string main = "http://schemas.openxmlformats.org/drawingml/2006/main";

    public static IEnumerable<(string Text, TextAnchoringTypeValues Value)> Values() =>
    [
        ("just", TextAnchoringTypeValues.Justified),
        ("dist", TextAnchoringTypeValues.Distributed),
    ];

    [Test]
    [MethodDataSource(nameof(Values))]
    public async Task ReadsAndWritesThem(string text, TextAnchoringTypeValues value)
    {
        var body = new BodyProperties($"""<a:bodyPr anchor="{text}" xmlns:a="{main}"/>""");
        var cell = new TableCellProperties($"""<a:tcPr anchor="{text}" xmlns:a="{main}"/>""");

        await Assert.That(body.Anchor!.HasValue).IsTrue();
        await Assert.That(body.Anchor.Value).IsEqualTo(value);
        await Assert.That(cell.Anchor!.HasValue).IsTrue();
        await Assert.That(cell.Anchor.Value).IsEqualTo(value);

        body = new()
        {
            Anchor = value
        };
        await Assert.That(body.OuterXml).Contains($"anchor=\"{text}\"");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(body)).IsEmpty();
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(cell)).IsEmpty();
    }

    [Test]
    public async Task ReadsADocumentOfPowerPoint()
    {
        using var stream = GetStream(TestDataStorage.O14ISOStrict.PowerPoint.Main_bodyPr_anchor_dist_pptx);
        using var document = PresentationDocument.Open(stream, false);
        var anchors = document.PresentationPart!.SlideParts
            .SelectMany(_ => _.Slide!.Descendants<BodyProperties>())
            .Select(_ => _.Anchor)
            .OfType<EnumValue<TextAnchoringTypeValues>>();

        await Assert.That(anchors.Any(_ => _.Value == TextAnchoringTypeValues.Distributed)).IsTrue();
    }
}
