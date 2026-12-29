using OfficeOpenXml.Office.PowerPoint.Y2023.M02.Main;
using OfficeOpenXml.Presentation;

/// <summary>
/// PowerPoint marks the placeholder for a Cameo, the picture of a camera, with an extension. The schema files have the element
/// in it, but not where it is, so it was an unknown element.
/// </summary>
public class CameoPlaceholderTests
{
    const string uri = "{56F484CC-4922-43CF-B6FB-B326C6A72FC8}";

    /// <summary>
    /// PowerPoint created both placeholders. The document is the one with the reactions to a comment.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.CommentReactions);
        using var document = PresentationDocument.Open(stream, false);
        var slide = document.PresentationPart!.SlideParts.Single();

        foreach (var root in new OpenXmlElement[] {slide.Slide!, slide.SlideLayoutPart!.SlideLayout!})
        {
            await Assert.That(root.Descendants<OpenXmlUnknownElement>()).IsEmpty();

            var mark = root.Descendants<PlaceholderTypeExtension>().Single();

            await Assert.That(mark.PlaceholderTypeACB!.CameoEmpty).IsNotNull();
            await Assert.That(((Extension) mark.Parent!).Uri!.Value).IsEqualTo(uri);
            await Assert.That(mark.Ancestors<PlaceholderShape>().Single().Type!.Value).IsEqualTo(PlaceholderValues.Media);
        }
    }

    [Test]
    public async Task RoundTrips()
    {
        var placeholder = new PlaceholderShape(
            new ExtensionListWithModification(
                new Extension(
                    new PlaceholderTypeExtension(
                        new PlaceholderTypeACB(
                            new CameoEmpty())))
                {
                    Uri = uri
                }))
        {
            Type = PlaceholderValues.Media,
            Index = 15,
        };

        await Assert.That(Validate(placeholder)).IsEmpty();
        await Assert.That(new PlaceholderShape(placeholder.OuterXml).Descendants<PlaceholderTypeExtension>().Single().PlaceholderTypeACB!.CameoEmpty).IsNotNull();
    }

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Description);
}
