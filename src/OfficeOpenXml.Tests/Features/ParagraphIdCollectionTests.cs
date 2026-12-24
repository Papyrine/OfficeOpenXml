#nullable enable

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Features;

/// <summary>
/// Checks that the collection of paragraph IDs follows changes to the document.
/// </summary>
public class ParagraphIdCollectionTests
{
    [Test]
    public async Task RemovedParagraph()
    {
        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        document.AddParagraphIdFeature();
        var ids = document.Features.GetRequired<IParagraphIdCollectionFeature>();

        var body = new Body();
        document.AddMainDocumentPart().Document = new Document(body);

        var first = body.AppendChild(new Paragraph());
        var second = body.AppendChild(new Paragraph());
        var firstId = first.ParagraphId!.Value!;
        await Assert.That(ids).IsEquivalentTo([firstId, second.ParagraphId!.Value!]);

        first.Remove();

        await Assert.That(ids).IsEquivalentTo([second.ParagraphId!.Value!]);
        await Assert.That(ids.Contains(firstId)).IsFalse();
    }

    [Test]
    public async Task RemovedPart()
    {
        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        document.AddParagraphIdFeature();
        var ids = document.Features.GetRequired<IParagraphIdCollectionFeature>();

        var main = document.AddMainDocumentPart();
        main.Document = new Document(new Body());

        var header = main.AddNewPart<HeaderPart>();
        header.Header = new Header();
        var paragraph = header.Header.AppendChild(new Paragraph());
        await Assert.That(ids).IsEquivalentTo([paragraph.ParagraphId!.Value!]);

        main.DeletePart(header);

        await Assert.That(ids).IsEmpty();
    }

    [Test]
    public async Task ReplacedRoot()
    {
        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        document.AddParagraphIdFeature();
        var ids = document.Features.GetRequired<IParagraphIdCollectionFeature>();

        var main = document.AddMainDocumentPart();
        var oldBody = new Body();
        main.Document = new Document(oldBody);

        main.Document = new Document(new Body());
        oldBody.AppendChild(new Paragraph());
        await Assert.That(ids).IsEmpty();

        var paragraph = main.Document.Body!.AppendChild(new Paragraph());
        await Assert.That(ids).IsEquivalentTo([paragraph.ParagraphId!.Value!]);
    }

    [Test]
    public async Task ExistingIdsAreShared()
    {
        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var shared = document.AddSharedParagraphIdFeature();
        shared.Add(["11111111", "22222222"]);

        await Assert.That(document.AddSharedParagraphIdFeature()).IsSameReferenceAs(shared);

        var body = new Body();
        document.AddMainDocumentPart().Document = new Document(body);
        var used = body.AppendChild(new Paragraph
        {
            ParagraphId = "11111111"
        });
        var unused = body.AppendChild(new Paragraph
        {
            ParagraphId = "33333333"
        });

        await Assert.That(used.ParagraphId!.Value).IsNotEqualTo("11111111");
        await Assert.That(unused.ParagraphId!.Value).IsEqualTo("33333333");
        await Assert.That(shared.Composite).IsEquivalentTo(["11111111", "22222222", used.ParagraphId!.Value!, "33333333"]);
    }
}
