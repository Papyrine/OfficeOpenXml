using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Adding, finding and removing parts, relationships and media.
/// </summary>
public class PartContainerTests
{
    const string imageType = "image/png";
    static readonly Uri uri = new("http://localhost/");

    [Test]
    public async Task DeletePartRemovesPartsOnlyItUses()
    {
        using var stream = new MemoryStream();
        using (var document = CreateDocument(stream))
        {
            var main = document.MainDocumentPart!;
            var header = main.AddNewPart<HeaderPart>("header");
            header.Header = new(new Paragraph());
            header.AddNewPart<ImagePart>(imageType, "own");
            var shared = header.AddNewPart<ImagePart>(imageType, "shared");
            main.AddPart(shared, "shared");

            await Assert.That(main.DeletePart(header)).IsTrue();

            await Assert.That(main.HeaderParts).IsEmpty();
            await Assert.That(main.ImageParts.Single()).IsSameReferenceAs(shared);
        }

        // Nothing is left behind in the file
        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.GetAllParts().Select(_ => _.GetType().Name)).IsEquivalentTo(["MainDocumentPart", "ImagePart"]);
        }
    }

    [Test]
    public async Task DeletePartReportsUnknownParts()
    {
        using var document = CreateDocument(new MemoryStream());
        using var other = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;

        await Assert.That(main.DeletePart("unknown")).IsFalse();
        await Assert.That(main.DeletePart((OpenXmlPart?)null)).IsFalse();
        Assert.ThrowsExactly<InvalidOperationException>(() => main.DeletePart(other.MainDocumentPart));
    }

    [Test]
    public async Task DeleteParts()
    {
        using var document = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;
        main.AddNewPart<HeaderPart>("header1");
        main.AddNewPart<HeaderPart>("header2");
        main.AddNewPart<FooterPart>("footer");

        main.DeleteParts(main.HeaderParts.ToList());

        await Assert.That(main.Parts.Select(_ => _.RelationshipId)).IsEquivalentTo(["footer"]);
    }

    /// <summary>
    /// Slide masters and layouts refer to each other, so following the parts has to stop at those already done.
    /// </summary>
    [Test]
    public async Task DeletePartsRecursivelyWhenPartsReferToEachOther()
    {
        using var document = PresentationDocument.Create(new MemoryStream(), PresentationDocumentType.Presentation);
        var presentation = document.AddPresentationPart();
        presentation.Presentation = new();
        var master = presentation.AddNewPart<SlideMasterPart>();
        var layout = master.AddNewPart<SlideLayoutPart>();
        layout.AddPart(master);
        layout.AddNewPart<ImagePart>(imageType, "layout");
        var slide = presentation.AddNewPart<SlidePart>();
        slide.AddPart(layout);
        slide.AddNewPart<ImagePart>(imageType, "slide");

        document.DeletePartsRecursivelyOfType<ImagePart>();

        await Assert.That(document.GetAllParts().Select(_ => _.GetType().Name))
            .IsEquivalentTo(["PresentationPart", "SlideMasterPart", "SlideLayoutPart", "SlidePart"]);
    }

    /// <summary>
    /// A part of the package itself, such as a thumbnail, can also belong to another part.
    /// </summary>
    [Test]
    public async Task GetAllPartsReturnsEachPartOnce()
    {
        using var document = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;
        var shared = document.AddExtendedPart("urn:shared", "text/plain", ".txt");
        main.AddPart(shared, "shared");
        var header = main.AddNewPart<HeaderPart>();

        await Assert.That(document.GetAllParts()).IsEquivalentTo(new OpenXmlPart[] { main, shared, header }, CollectionOrdering.Matching);
    }

    [Test]
    public async Task GetParentParts()
    {
        using var document = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;
        var header = main.AddNewPart<HeaderPart>();
        var image = header.AddNewPart<ImagePart>(imageType, "image");
        main.AddPart(image);

        await Assert.That(image.GetParentParts()).IsEquivalentTo(new OpenXmlPart[] { main, header });
        await Assert.That(header.GetParentParts()).IsEquivalentTo(new OpenXmlPart[] { main });

        // The parent of the main part is the package, which isn't a part
        await Assert.That(main.GetParentParts()).IsEmpty();
    }

    [Test]
    public async Task AddNewPartChecksTheRequest()
    {
        using var document = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;
        main.AddNewPart<HeaderPart>("header");
        main.AddNewPart<StyleDefinitionsPart>();

        // The ID has to be a unique XML name
        Assert.ThrowsExactly<ArgumentException>(() => main.AddNewPart<HeaderPart>("header"));
        Assert.ThrowsExactly<ArgumentException>(() => main.AddNewPart<HeaderPart>(string.Empty));
        Assert.ThrowsExactly<ArgumentException>(() => main.AddNewPart<HeaderPart>("1 a"));

        // The content type has to fit the part
        Assert.ThrowsExactly<ArgumentException>(() => main.AddNewPart<ImagePart>(string.Empty));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => main.AddNewPart<HeaderPart>(imageType, null));

        // The part has to be one that a document can have, and have again
        Assert.ThrowsExactly<OpenXmlPackageException>(() => main.AddNewPart<SlidePart>());
        Assert.ThrowsExactly<OpenXmlPackageException>(() => main.AddNewPart<StyleDefinitionsPart>());
        Assert.ThrowsExactly<OpenXmlPackageException>(() => main.AddNewPart<ExtendedPart>(imageType));

        await Assert.That(main.Parts.Count()).IsEqualTo(2);
    }

    [Test]
    public async Task AddPartChecksTheRequest()
    {
        using var document = CreateDocument(new MemoryStream());
        using var other = CreateDocument(new MemoryStream());
        using var presentation = PresentationDocument.Create(new MemoryStream(), PresentationDocumentType.Presentation);
        var main = document.MainDocumentPart!;
        var styles = main.AddNewPart<StyleDefinitionsPart>("styles");

        // Adding a part again returns it, unless that's under another ID
        await Assert.That(main.AddPart(styles)).IsSameReferenceAs(styles);
        await Assert.That(main.AddPart(styles, "styles")).IsSameReferenceAs(styles);
        Assert.ThrowsExactly<InvalidOperationException>(() => main.AddPart(styles, "other"));

        // Only one is allowed
        var otherStyles = other.MainDocumentPart!.AddNewPart<StyleDefinitionsPart>();
        Assert.ThrowsExactly<OpenXmlPackageException>(() => main.AddPart(otherStyles));

        // Not a part that a document can have
        var slide = presentation.AddPresentationPart().AddNewPart<SlidePart>();
        Assert.ThrowsExactly<InvalidOperationException>(() => main.AddPart(slide));

        // Unknown parts are always allowed
        var unknown = other.MainDocumentPart!.AddExtendedPart("urn:unknown", "text/plain", ".txt");
        await Assert.That(main.AddPart(unknown, "unknown").RelationshipType).IsEqualTo("urn:unknown");
        await Assert.That(main.GetPartById("unknown")).IsTypeOf<ExtendedPart>();
    }

    [Test]
    public async Task ExternalRelationships()
    {
        using var document = CreateDocument(new MemoryStream());
        using var other = CreateDocument(new MemoryStream());
        var main = document.MainDocumentPart!;
        var first = main.AddExternalRelationship("urn:external", uri, "first");
        main.AddExternalRelationship("urn:external", uri, "second");
        main.AddHyperlinkRelationship(uri, true, "link");

        await Assert.That(main.GetExternalRelationship("first")).IsSameReferenceAs(first);
        await Assert.That(main.GetReferenceRelationship("first")).IsSameReferenceAs(first);
        await Assert.That(main.GetReferenceRelationship("link")).IsTypeOf<HyperlinkRelationship>();
        Assert.ThrowsExactly<KeyNotFoundException>(() => main.GetExternalRelationship("link"));
        Assert.ThrowsExactly<KeyNotFoundException>(() => main.GetExternalRelationship("unknown"));
        Assert.ThrowsExactly<KeyNotFoundException>(() => main.GetReferenceRelationship("unknown"));

        main.DeleteExternalRelationship(first);
        main.DeleteExternalRelationship("second");

        await Assert.That(main.ExternalRelationships).IsEmpty();
        await Assert.That(main.HyperlinkRelationships).HasSingleItem();
        Assert.ThrowsExactly<KeyNotFoundException>(() => main.DeleteExternalRelationship("first"));
        Assert.ThrowsExactly<InvalidOperationException>(() => main.DeleteExternalRelationship(first));
        Assert.ThrowsExactly<InvalidOperationException>(
            () => main.DeleteExternalRelationship(other.MainDocumentPart!.AddExternalRelationship("urn:external", uri)));

        // Hyperlinks have their own method
        Assert.ThrowsExactly<InvalidOperationException>(
            () => main.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", uri));
    }

    [Test]
    public async Task MediaIsDeletedOnceNothingRefersToIt()
    {
        using var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
        {
            var presentation = document.AddPresentationPart();
            presentation.Presentation = new();
            var slide = presentation.AddNewPart<SlidePart>("slide");

            var video = document.CreateMediaDataPart("video/mp4", ".mp4");
            video.FeedData(new MemoryStream([1]));
            var unused = document.CreateMediaDataPart(MediaDataPartType.Mp3);
            unused.FeedData(new MemoryStream([2]));
            document.CreateMediaDataPart("audio/wav").FeedData(new MemoryStream([3]));
            await Assert.That(document.DataParts.Count()).IsEqualTo(3);

            var reference = slide.AddVideoReferenceRelationship(video);
            Assert.ThrowsExactly<InvalidOperationException>(() => document.DeletePart(video));

            await Assert.That(document.DeletePart(unused)).IsTrue();
            await Assert.That(document.DataParts.Count()).IsEqualTo(2);
            await Assert.That(reference.DataPart).IsSameReferenceAs(video);
        }

        // The one that was never used is removed when the document is closed
        using (var document = PresentationDocument.Open(stream, true))
        {
            var video = await Assert.That(document.DataParts).HasSingleItem();
            await Assert.That(video.ContentType).IsEqualTo("video/mp4");

            var slide = document.PresentationPart!.GetPartById("slide");
            slide.DeleteReferenceRelationship(slide.DataPartReferenceRelationships.Single());
            await Assert.That(document.DeletePart(video)).IsTrue();
            await Assert.That(document.DataParts).IsEmpty();
        }
    }

    [Test]
    public void MediaFromAnotherDocumentIsRejected()
    {
        using var document = CreateDocument(new MemoryStream());
        using var other = CreateDocument(new MemoryStream());

        Assert.ThrowsExactly<InvalidOperationException>(() => document.DeletePart(other.CreateMediaDataPart(MediaDataPartType.Wav)));
    }

    static WordprocessingDocument CreateDocument(Stream stream)
    {
        var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        document.AddMainDocumentPart().Document = new(new Body());

        return document;
    }
}
