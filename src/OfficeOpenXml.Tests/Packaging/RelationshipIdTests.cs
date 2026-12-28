using OfficeOpenXml.Presentation;

namespace OfficeOpenXml.Packaging.Tests;

/// <summary>
/// The parts, links, other external relationships and media of a part share their IDs. A part that was added with one
/// that is in use got no relationship, and no error said so. It was gone when the document was opened again, and so was
/// a part that had the ID before.
/// </summary>
public class RelationshipIdTests
{
    const string imageType = "image/png";
    const string relationshipType = "urn:unknown";
    static readonly Uri uri = new("http://localhost/");

    // One of each kind of relationship
    static readonly string[] usedIds = ["part", "link", "external", "media"];

    public static IEnumerable<Func<(string, Action<OpenXmlPart, string>)>> Adds()
    {
        (string, Action<OpenXmlPart, string>)[] adds =
        [
            ("AddNewPart", (part, id) => part.AddNewPart<ImagePart>(imageType, id)),
            ("AddNewPart with a fixed content type", (part, id) => part.AddNewPart<NotesSlidePart>(id)),
            ("AddImagePart", (part, id) => ((SlidePart) part).AddImagePart(ImagePartType.Png, id)),
            ("AddImagePart with a content type", (part, id) => ((SlidePart) part).AddImagePart(imageType, id)),
            ("AddExtendedPart", (part, id) => part.AddExtendedPart(relationshipType, "text/plain", ".txt", id)),
            ("AddPart", (part, id) => part.AddPart(SharedImage(part), id)),
            ("AddPart from another document", (part, id) =>
            {
                using var other = CreateDocument(new MemoryStream());
                part.AddPart(SharedImage(other.PresentationPart!), id);
            }),
            ("CreateRelationshipToPart", (part, id) => part.CreateRelationshipToPart(SharedImage(part), id)),
            ("ChangeIdOfPart", (part, id) => part.ChangeIdOfPart(part.GetPartById("own"), id))
        ];

        return adds.Select(_ => new Func<(string, Action<OpenXmlPart, string>)>(() => _));
    }

    [Test]
    [MethodDataSource(nameof(Adds))]
    public async Task UsedIdIsRejected(string name, Action<OpenXmlPart, string> add)
    {
        using var stream = new MemoryStream();
        List<string> before;
        using (var document = CreateDocument(stream))
        {
            var slide = document.PresentationPart!.GetPartById("slide");
            before = Relationships(slide);

            foreach (var id in usedIds)
            {
                var exception = Assert.ThrowsExactly<ArgumentException>(() => add(slide, id));
                await Assert.That(exception.Message).StartsWith("Id conflicts with the Id of an existing relationship.").Because(id);
                await Assert.That(Relationships(slide)).IsEquivalentTo(before, CollectionOrdering.Matching).Because(id);
            }
        }

        await Assert.That(PartNames(stream)).IsEquivalentTo(PartNamesOfNewDocument(), CollectionOrdering.Matching).Because(name);

        using (var document = PresentationDocument.Open(stream, false))
        {
            await Assert.That(Relationships(document.PresentationPart!.GetPartById("slide"))).IsEquivalentTo(before).Because(name);
        }
    }

    [Test]
    [MethodDataSource(nameof(Adds))]
    public async Task FreeIdIsKept(string name, Action<OpenXmlPart, string> add)
    {
        using var stream = new MemoryStream();
        List<string> before;
        using (var document = CreateDocument(stream))
        {
            var slide = document.PresentationPart!.GetPartById("slide");

            // An ID can be used again once nothing has it
            slide.DeletePart("part");
            slide.DeleteReferenceRelationship("link");
            add(slide, "part");
            before = Relationships(slide);
        }

        using (var document = PresentationDocument.Open(stream, false))
        {
            var slide = document.PresentationPart!.GetPartById("slide");
            await Assert.That(slide.TryGetPartById("part", out _)).IsTrue().Because(name);
            await Assert.That(Relationships(slide)).IsEquivalentTo(before).Because(name);
        }
    }

    /// <summary>
    /// Parts of an unknown type can have any part, so they add them with code of their own.
    /// </summary>
    [Test]
    public async Task UsedIdIsRejectedByExtendedPart()
    {
        using var document = CreateDocument(new MemoryStream());
        var part = document.PresentationPart!.AddExtendedPart(relationshipType, "text/plain", ".txt", "extended");
        part.AddHyperlinkRelationship(uri, true, "link");
        part.AddNewPart<ImagePart>(imageType, "part");
        var before = Relationships(part);

        foreach (var id in new[] { "link", "part" })
        {
            Assert.ThrowsExactly<ArgumentException>(() => part.AddNewPart<ImagePart>(imageType, id));
            Assert.ThrowsExactly<ArgumentException>(() => part.AddPart(SharedImage(part), id));
            Assert.ThrowsExactly<ArgumentException>(() => part.AddExtendedPart(relationshipType, "text/plain", ".txt", id));
        }

        await Assert.That(Relationships(part)).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    /// <summary>
    /// The other way around, <see cref="Package"/> finds out.
    /// </summary>
    [Test]
    public async Task UsedIdIsRejectedForLinks()
    {
        using var document = CreateDocument(new MemoryStream());
        var slide = (SlidePart) document.PresentationPart!.GetPartById("slide");
        var before = Relationships(slide);

        foreach (var id in usedIds)
        {
            Assert.ThrowsExactly<XmlException>(() => slide.AddHyperlinkRelationship(uri, true, id));
            Assert.ThrowsExactly<XmlException>(() => slide.AddExternalRelationship(relationshipType, uri, id));
            Assert.ThrowsExactly<XmlException>(() => slide.AddVideoReferenceRelationship((MediaDataPart) document.DataParts.Single(), id));
        }

        await Assert.That(Relationships(slide)).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    static PresentationDocument CreateDocument(Stream stream)
    {
        var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation);
        var presentation = document.AddPresentationPart();
        presentation.Presentation = new();

        var other = presentation.AddNewPart<SlidePart>("other");
        other.AddNewPart<ImagePart>(imageType, "shared").FeedData(new MemoryStream([1]));

        var slide = presentation.AddNewPart<SlidePart>("slide");
        slide.AddNewPart<ImagePart>(imageType, "own").FeedData(new MemoryStream([2]));
        slide.AddNewPart<ImagePart>(imageType, "part").FeedData(new MemoryStream([3]));
        slide.AddHyperlinkRelationship(uri, true, "link");
        slide.AddExternalRelationship(relationshipType, uri, "external");
        var video = document.CreateMediaDataPart("video/mp4", ".mp4");
        video.FeedData(new MemoryStream([4]));
        slide.AddVideoReferenceRelationship(video, "media");

        return document;
    }

    // An image that another slide has
    static OpenXmlPart SharedImage(OpenXmlPart part) =>
        ((PresentationDocument) part.OpenXmlPackage).PresentationPart!.GetPartById("other").GetPartById("shared");

    static List<string> Relationships(OpenXmlPart part) =>
    [
        .. part.Parts.Select(_ => $"{_.RelationshipId} {_.OpenXmlPart.Uri}"),
        .. part.HyperlinkRelationships.Select(_ => $"{_.Id} {_.Uri}"),
        .. part.ExternalRelationships.Select(_ => $"{_.Id} {_.Uri}"),
        .. part.DataPartReferenceRelationships.Select(_ => $"{_.Id} {_.DataPart.Uri}")
    ];

    static List<string> PartNamesOfNewDocument()
    {
        using var stream = new MemoryStream();
        CreateDocument(stream).Dispose();
        return PartNames(stream);
    }

    // Every file in the package, so also a part that nothing refers to
    static List<string> PartNames(MemoryStream stream)
    {
        using var archive = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        return archive.Entries.Select(_ => _.FullName).Order(StringComparer.Ordinal).ToList();
    }
}
