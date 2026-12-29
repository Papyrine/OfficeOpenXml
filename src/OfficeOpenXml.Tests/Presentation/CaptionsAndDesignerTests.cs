using OfficeOpenXml.Office2010.PowerPoint;
using OfficeOpenXml.Office2016.Presentation;
using OfficeOpenXml.Office2019.Presentation;
using OfficeOpenXml.Office2021.PowerPoint.Designer;
using OfficeOpenXml.Presentation;
using ApplicationNonVisualDrawingProperties = OfficeOpenXml.Presentation.ApplicationNonVisualDrawingProperties;
using Extension = OfficeOpenXml.Presentation.Extension;

/// <summary>
/// The captions of a sound, what the designer of PowerPoint and the classification of a document mark in a shape, and whether
/// to open a presentation as read-only. The schema files have the elements, but not where they are, so they were unknown.
/// </summary>
public class CaptionsAndDesignerTests
{
    /// <summary>
    /// The elements were written by hand, and PowerPoint wrote them again.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.CaptionsAndDesigner);
        using var document = PresentationDocument.Open(stream, false);

        var unknown = document.GetAllParts()
            .Select(_ => _.RootElement)
            .OfType<OpenXmlElement>()
            .SelectMany(_ => _.Descendants<OpenXmlUnknownElement>());

        await Assert.That(unknown).IsEmpty();

        var recommended = document.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.Descendants<ReadonlyRecommended>().Single();

        await Assert.That(recommended.Val!.Value).IsTrue();
        await Assert.That(((PresentationPropertiesExtension)recommended.Parent!).Uri!.Value).IsEqualTo("{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}");

        var slide = document.PresentationPart.SlideParts.Single();
        var element = slide.Slide!.Descendants<DesignElement>().Single();
        var classification = slide.Slide.Descendants<ClassificationOutcome>().Single();
        var designer = slide.Slide.Descendants<DesignerDrawingProps>().Single();

        await Assert.That(element.Val!.Value).IsTrue();
        await Assert.That(classification.Val!.Value).IsEqualTo(ClassificationOutcomeType.Ftr);
        await Assert.That(designer.EdtDesignElem!.Value).IsTrue();
        await Assert.That(designer.Descendants<DesignerTag>().Select(_ => $"{_.Name!.Value} {_.Val!.Value}")).IsEquivalentTo(["NAME value"]);

        OpenXmlElement[] ofShape = [element, classification, designer];

        await Assert.That(ofShape.Select(_ => ((ApplicationNonVisualDrawingPropertiesExtension)_.Parent!).Uri!.Value!)).IsEquivalentTo(
            [
                "{386F3935-93C4-4BCD-93E2-E3B085C9AB24}",
                "{1162E1C5-73C7-4A58-AE30-91384D911F3F}",
                "{E7BDC344-281C-4309-B0C6-D0EE65EED2A8}",
            ],
            CollectionOrdering.Matching);

        var tracks = slide.Slide.Descendants<Media>().Single().Descendants<TracksInfo>().Single();
        var track = tracks.Descendants<Track>().Single();

        await Assert.That(((Extension)tracks.Parent!).Uri!.Value).IsEqualTo("{3AFAAA56-56D3-431D-BCD4-E75A35582382}");
        await Assert.That(tracks.DisplayLoc!.Value).IsEqualTo(DisplayLocation.Slide);
        await Assert.That($"{track.Label!.Value} {track.Lang!.Value}").IsEqualTo("English en-US");
        await Assert.That(slide.GetPartById(track.Embed!.Value!).ContentType).IsEqualTo("text/vtt");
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
        using var stream = GetStream(TestFiles.CaptionsAndDesigner);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath} {_.Description}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// PowerPoint refuses a file with these values. Validation didn't report them in an unknown element.
    /// </summary>
    [Test]
    [Arguments("designElem", "http://schemas.microsoft.com/office/powerpoint/2015/main", "val")]
    [Arguments("classification", "http://schemas.microsoft.com/office/powerpoint/2018/4/main", "val")]
    [Arguments("designPr", "http://schemas.microsoft.com/office/powerpoint/2020/02/main", "edtDesignElem")]
    public async Task ReportsValuesThatPowerPointRefuses(string name, string namespaceUri, string attribute)
    {
        var properties = new ApplicationNonVisualDrawingProperties(
            $"""<p:nvPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:extLst><p:ext uri="uri"><x:{name} xmlns:x="{namespaceUri}" {attribute}="other"/></p:ext></p:extLst></p:nvPr>""");

        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(properties)
            .Select(_ => $"{_.Id} {_.Node!.LocalName}");

        await Assert.That(errors).IsEquivalentTo([$"Sch_AttributeValueDataTypeDetailed {name}"]);
    }
}
