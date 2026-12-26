using OfficeOpenXml.Features;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Elements that are read get the context of their part passed down, and don't each look for it from where they are in
/// the tree. These read elements that are nested deeply, with everything that uses the context.
/// </summary>
public class NestedLoadingTests
{
    const int depth = 40;

    [Test]
    public async Task WithoutProcessingEverythingIsKept()
    {
        using var stream = CreateNested();
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.Document!.Body!;
        var paragraphs = body.Descendants<Paragraph>().ToList();

        await Assert.That(paragraphs.Select(_ => _.InnerText)).IsEquivalentTo(["inner", "choice", "fallback"], CollectionOrdering.Matching);
        await Assert.That(paragraphs[0].Ancestors<Table>().Count()).IsEqualTo(depth);
        await Assert.That(paragraphs[0].ParagraphId!.Value).IsEqualTo("0A1B2C3D");
        await Assert.That(paragraphs[0].RsidParagraphAddition!.Value).IsEqualTo("00AB12CD");
        await Assert.That(body.Descendants<AlternateContent>().Count()).IsEqualTo(1);
    }

    [Test]
    public async Task ProcessingForAVersionWithoutTheNamespace()
    {
        // Word 2007 doesn't have the namespace, and the document says that it can be ignored
        using var stream = CreateNested();
        using var document = WordprocessingDocument.Open(stream, false, Processing(FileFormatVersions.Office2007));
        var body = document.MainDocumentPart!.Document!.Body!;
        var paragraphs = body.Descendants<Paragraph>().ToList();

        await Assert.That(paragraphs.Select(_ => _.InnerText)).IsEquivalentTo(["inner", "fallback"], CollectionOrdering.Matching);
        await Assert.That(paragraphs[0].Ancestors<Table>().Count()).IsEqualTo(depth);
        await Assert.That(paragraphs[1].Ancestors<Table>().Count()).IsEqualTo(depth);
        await Assert.That(paragraphs[0].ParagraphId).IsNull();
        await Assert.That(paragraphs[0].RsidParagraphAddition!.Value).IsEqualTo("00AB12CD");
        await Assert.That(body.Descendants<AlternateContent>().Count()).IsEqualTo(0);
    }

    [Test]
    public async Task ProcessingForAVersionWithTheNamespace()
    {
        using var stream = CreateNested();
        using var document = WordprocessingDocument.Open(stream, false, Processing(FileFormatVersions.Office2010));
        var body = document.MainDocumentPart!.Document!.Body!;
        var paragraphs = body.Descendants<Paragraph>().ToList();

        await Assert.That(paragraphs.Select(_ => _.InnerText)).IsEquivalentTo(["inner", "choice"], CollectionOrdering.Matching);
        await Assert.That(paragraphs[0].Ancestors<Table>().Count()).IsEqualTo(depth);
        await Assert.That(paragraphs[1].Ancestors<Table>().Count()).IsEqualTo(depth);
        await Assert.That(paragraphs[0].ParagraphId!.Value).IsEqualTo("0A1B2C3D");
        await Assert.That(body.Descendants<AlternateContent>().Count()).IsEqualTo(0);
    }

    [Test]
    public async Task EveryElementHasTheMetadataThatItsFeaturesGive()
    {
        // An element that is read gets its metadata from the context. Asking its features has to give the same one.
        using var stream = CreateNested();
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.Document!.Body!;
        var factory = body.Features.GetRequired<IElementMetadataFactoryFeature>();
        var elements = body.Descendants().ToList();

        var different = elements
            .Where(_ => !ReferenceEquals(_.Metadata, factory.GetMetadata(_)) ||
                        !ReferenceEquals(_.Metadata, _.Features.Get<IElementMetadata>()))
            .Select(_ => _.LocalName)
            .ToList();

        await Assert.That(elements.Count).IsGreaterThan(depth * 3);
        await Assert.That(different).IsEmpty();
    }

    static OpenSettings Processing(FileFormatVersions version) =>
        new()
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, version),
        };

    // A paragraph with an attribute of a later version, and a choice that needs that version, inside nested tables
    static MemoryStream CreateNested()
    {
        var open = string.Concat(Enumerable.Repeat("<w:tbl><w:tr><w:tc>", depth));
        var close = string.Concat(Enumerable.Repeat("</w:tc></w:tr></w:tbl>", depth));
        var xml =
            $"""
             <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body>{open}<w:p w14:paraId="0A1B2C3D" w:rsidR="00AB12CD"><w:r><w:t>inner</w:t></w:r></w:p><mc:AlternateContent><mc:Choice Requires="w14"><w:p><w:r><w:t>choice</w:t></w:r></w:p></mc:Choice><mc:Fallback><w:p><w:r><w:t>fallback</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>{close}</w:body></w:document>
             """;

        var stream = new MemoryStream();

        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(xml));

            document.AddMainDocumentPart().FeedData(content);
        }

        stream.Position = 0;

        return stream;
    }
}
