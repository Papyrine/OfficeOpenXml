using OfficeOpenXml.Office2013.PowerPoint;
using OfficeOpenXml.Presentation;

/// <summary>
/// The mark of a narration, which PowerPoint 2013 added to shapes. The schema files don't have it, so it was an unknown
/// element.
/// </summary>
public class NarrationTests
{
    const string uri = "{42D2F446-02D8-4167-A562-619A0277C38B}";

    /// <summary>
    /// The mark was written by hand, and PowerPoint wrote it again. It left out the ones that were false.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.Narration);
        using var document = PresentationDocument.Open(stream, false);
        var slide = document.PresentationPart!.SlideParts.Single().Slide!;

        await Assert.That(slide.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var narration = slide.Descendants<IsNarration>().Single();

        await Assert.That(narration.Val!.Value).IsTrue();

        var extension = (ApplicationNonVisualDrawingPropertiesExtension)narration.Parent!;

        await Assert.That(extension.Uri!.Value).IsEqualTo(uri);
        await Assert.That(extension.Ancestors<Shape>().Single().NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value).IsEqualTo("Narration 10");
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
        using var stream = GetStream(TestFiles.Narration);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    public async Task RoundTrips()
    {
        var properties = new ApplicationNonVisualDrawingProperties(
            new ApplicationNonVisualDrawingPropertiesExtensionList(
                new ApplicationNonVisualDrawingPropertiesExtension(
                    new IsNarration
                    {
                        Val = true
                    })
                {
                    Uri = uri
                }));

        await Assert.That(properties.OuterXml).Contains("<p15:isNarration val=\"1\" xmlns:p15=\"http://schemas.microsoft.com/office/powerpoint/2012/main\" />");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(properties)).IsEmpty();
        await Assert.That(new ApplicationNonVisualDrawingProperties(properties.OuterXml).Descendants<IsNarration>().Single().Val!.Value).IsTrue();

        // It doesn't have to be there, and is false then
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(new IsNarration())).IsEmpty();
    }
}
