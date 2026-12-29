using OfficeOpenXml.Office2019.Presentation;
using OfficeOpenXml.Presentation;
using A = OfficeOpenXml.Drawing;

/// <summary>
/// The zooms of PowerPoint 2019: pictures of slides that a show goes to. The schema files don't have their namespaces, so
/// they were unknown elements.
/// </summary>
public class ZoomTests
{
    const string id = "{7D5C2C8A-1111-4C5B-9F0B-0E0A1B2C3D4E}";

    /// <summary>
    /// The document was saved by PowerPoint.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.Zoom);
        using var document = PresentationDocument.Open(stream, false);
        var presentation = document.PresentationPart!;
        var slides = presentation.SlideParts.Select(_ => _.Slide!).ToList();

        await Assert.That(slides.SelectMany(_ => _.Descendants<OpenXmlUnknownElement>())).IsEmpty();

        var ids = presentation.Presentation!.SlideIdList!.Elements<SlideId>().Select(_ => _.Id!.Value).ToList();
        var sections = presentation.Presentation.Descendants<OfficeOpenXml.Office2010.PowerPoint.Section>().Select(_ => _.Id!.Value!).ToList();

        var slide = slides.SelectMany(_ => _.Descendants<SlideZoom>()).Single().SlideZoomObject!;
        await Assert.That(ids).Contains(slide.SlideId!.Value);
        var properties = slide.SlideZoomObjectProperties!;
        await Assert.That(properties.ReturnToParent!.Value).IsFalse();
        await Assert.That(properties.ShowBackground!.Value).IsFalse();
        await Assert.That(properties.TransitionDuration!.Value).IsEqualTo("1000");
        await Assert.That(properties.ZoomBlipFill!.Blip!.Embed!.Value).IsNotNull();
        await Assert.That(properties.ZoomShapeProperties!.Transform2D!.Extents!.Cx!.Value).IsEqualTo(3048000);

        // The ID that PowerPoint gave the slide
        var target = (SlidePart)presentation.GetPartById(presentation.Presentation.SlideIdList.Elements<SlideId>().Single(_ => _.Id!.Value == slide.SlideId.Value).RelationshipId!.Value!);
        await Assert.That(target.Slide!.Descendants<OfficeOpenXml.Office2010.PowerPoint.CreationId>().Single().Val!.Value).IsEqualTo(slide.CreationId!.Value);

        var section = slides.SelectMany(_ => _.Descendants<SectionZoom>()).Single().SectionZoomObject!;
        await Assert.That(sections).Contains(section.SectionId!.Value!);
        await Assert.That(section.SectionZoomObjectProperties!.ReturnToParent).IsNull();

        var summary = slides.SelectMany(_ => _.Descendants<SummaryZoom>()).Single();
        await Assert.That(summary.Elements<SummaryZoomObject>().Select(_ => _.SectionId!.Value!)).IsEquivalentTo(sections, CollectionOrdering.Matching);
        await Assert.That(summary.LastChild).IsTypeOf<GridLayout>();
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatPowerPointSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.Zoom);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// Office 2019 has the namespaces that <c>mc:Choice</c> requires. The fallback is a picture with a link.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2016, 0)]
    [Arguments(FileFormatVersions.Office2019, 3)]
    public async Task IsChosenForVersionsThatHaveIt(FileFormatVersions version, int expected)
    {
        using var stream = GetStream(TestFiles.Zoom);
        using var document = PresentationDocument.Open(stream, false, new()
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, version)
        });

        var zooms = document.PresentationPart!.SlideParts
            .SelectMany(_ => _.Slide!.Descendants<A.GraphicData>())
            .Select(_ => _.FirstChild!)
            .Where(_ => _ is SlideZoom or SectionZoom or SummaryZoom);

        await Assert.That(zooms.Count()).IsEqualTo(expected);
    }

    [Test]
    public async Task ZoomsOfCodeAreValid()
    {
        var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
        OpenXmlElement[] zooms =
        [
            new SlideZoom(
                new SlideZoomObject(Fill(new SlideZoomObjectProperties()))
                {
                    SlideId = 256
                }),
            new SectionZoom(
                new SectionZoomObject(Fill(new SectionZoomObjectProperties()))
                {
                    SectionId = id
                }),
            new SummaryZoom(
                new SummaryZoomObject(Fill(new SummaryZoomObjectProperties()))
                {
                    SectionId = id,
                    Title = "First",
                    OffsetFactorX = 5000,
                    ScaleFactorX = 50000
                },
                new FixedLayout())
        ];

        foreach (var zoom in zooms)
        {
            await Assert.That(validator.Validate(zoom).Select(_ => _.Description)).IsEmpty();
            await Assert.That(new A.GraphicData(zoom.OuterXml.Insert(0, "<a:graphicData xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">") + "</a:graphicData>").FirstChild!.GetType()).IsEqualTo(zoom.GetType());
        }
    }

    [Test]
    public async Task WrongZoomsAreReported()
    {
        var validator = new OpenXmlValidator(FileFormatVersions.Office2019);

        // Without a layout, without the ID of a section, and with an ID that slides can't have
        await Assert.That(validator.Validate(new SummaryZoom()).Select(_ => _.Id)).IsEquivalentTo(["Sch_IncompleteContentExpectingComplex"]);
        await Assert.That(validator.Validate(new SectionZoomObject(Fill(new SectionZoomObjectProperties()))).Select(_ => _.Id)).IsEquivalentTo(["Sch_MissRequiredAttribute"]);
        await Assert.That(validator.Validate(
            new SlideZoomObject(Fill(new SlideZoomObjectProperties()))
            {
                SlideId = 1
            }).Select(_ => _.Id)).IsEquivalentTo(["Sch_AttributeValueDataTypeDetailed"]);
    }

    static ZoomObjectProperties Fill(ZoomObjectProperties properties)
    {
        properties.Id = id;
        properties.ImageType = ZoomObjectImageValues.Cover;
        properties.ZoomBlipFill = new();
        properties.ZoomShapeProperties = new();
        return properties;
    }
}
