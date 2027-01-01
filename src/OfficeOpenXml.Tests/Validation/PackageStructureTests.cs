using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Validates files whose parts are put together in ways the library itself wouldn't allow.
/// </summary>
public class PackageStructureTests
{
    const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    static readonly Uri document = new("/word/document.xml", UriKind.Relative);

    [Test]
    public async Task OnlyOnePartAllowed() =>
        await Assert.That(Validate(_ =>
            {
                // ReSharper disable once RedundantSuppressNullableWarningExpression
                var part = _.CreatePart(new("/word/styles2.xml", UriKind.Relative), "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")!;
                using (var writer = new StreamWriter(part.GetStream(FileMode.Create)))
                {
                    writer.Write("""<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>""");
                }

                _.GetPart(document).CreateRelationship(part.Uri, TargetMode.Internal, $"{relationships}styles");
            }))
            .IsEquivalentTo([$"Pkg_OnlyOnePartAllowed: The package/part 'MainDocumentPart{{/word/document.xml}}' can only have one instance of relationship that targets part '{relationships}styles'."]);

    [Test]
    public async Task RequiredPart()
    {
        using var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
        {
            document.AddPresentationPart().Presentation = new();
        }

        using (var document = PresentationDocument.Open(stream, false))
        {
            await Assert.That(Validate(document))
                .Contains($"Pkg_RequiredPartDoNotExist: A required part '{relationships}slideMaster' is missing.");
        }
    }

    [Test]
    public async Task MediaReferenceNotAllowed() =>
        await Assert.That(Validate(_ =>
            {
                // ReSharper disable once RedundantSuppressNullableWarningExpression
                var video = _.CreatePart(new("/media/video.mp4", UriKind.Relative), "video/mp4")!;
                _.GetPart(new("/word/styles.xml", UriKind.Relative)).CreateRelationship(video.Uri, TargetMode.Internal, $"{relationships}video");
            }))
            .IsEquivalentTo(["Pkg_DataPartReferenceIsNotAllowed: The package/part 'StyleDefinitionsPart{/word/styles.xml}' cannot have a relationship that targets part '/media/video.mp4'."]);

    [Test]
    public async Task UnknownPartsAreAllowed() =>
        await Assert.That(Validate(_ =>
            {
                // ReSharper disable once RedundantSuppressNullableWarningExpression
                var part = _.CreatePart(new("/word/other.txt", UriKind.Relative), "text/plain")!;
                _.GetPart(document).CreateRelationship(part.Uri, TargetMode.Internal, "urn:other");
            }))
            .IsEmpty();

    static List<string> Validate(Action<Package> change)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body());
            main.AddNewPart<StyleDefinitionsPart>().Styles = new();
        }

        using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
        {
            change(package);
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            return Validate(document);
        }
    }

    static List<string> Validate(OpenXmlPackage document) =>
        new OpenXmlValidator().Validate(document).Select(_ => $"{_.Id}: {_.Description}").ToList();
}
