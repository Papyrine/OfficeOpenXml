using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Elements are loaded by recursion, so a part that is nested deeply enough uses up the stack, which ends the process.
/// When the limit isn't checked in time, these tests don't fail: the test run stops.
/// </summary>
public class MaxDepthInPartTests
{
    // The document, its body and the paragraph, run and text in the last cell
    const int around = 5;

    const int perTable = 3;

    static OpenSettings Limit(int depth) =>
        new()
        {
            MaxDepthInPart = depth
        };

    [Test]
    [Arguments(1_000)]
    [Arguments(100_000)]
    public async Task NestedTooDeepThrows(int tables)
    {
        using var stream = Create(Tables(tables));
        using var document = WordprocessingDocument.Open(stream, false, Limit(256));
        var main = document.MainDocumentPart!;

        var exception = await Assert.That(() => main.Document).Throws<InvalidDataException>();
        await Assert.That(exception!.InnerException!.Message).IsEqualTo("The part has elements that are nested more than 256 deep.");

        // Nothing of it was kept, so it is refused again
        await Assert.That(main.IsRootElementLoaded).IsFalse();
        await Assert.That(() => main.Document).Throws<InvalidDataException>();
    }

    [Test]
    public async Task TheLimitIsTheDeepestThatIsRead()
    {
        const int tables = 20;
        const int deepest = (tables * perTable) + around;
        using var stream = Create(Tables(tables));

        using (var document = WordprocessingDocument.Open(stream, false, Limit(deepest)))
        {
            await Assert.That(document.MainDocumentPart!.Document!.Descendants<Table>().Count()).IsEqualTo(tables);
            await Assert.That(document.MainDocumentPart.Document.InnerText).IsEqualTo("inner");
        }

        using (var document = WordprocessingDocument.Open(stream, false, Limit(deepest - 1)))
        {
            await Assert.That(() => document.MainDocumentPart!.Document).Throws<InvalidDataException>();
        }
    }

    [Test]
    public async Task OnlyElementsCount()
    {
        // The text, comment and instruction are one deeper than the paragraph
        using var stream = Create("<w:p>\n<!-- <a><b> --><?go <a>?></w:p>");
        using var document = WordprocessingDocument.Open(stream, false, Limit(3));

        await Assert.That(document.MainDocumentPart!.Document!.Descendants<Paragraph>().Count()).IsEqualTo(1);
    }

    [Test]
    [Arguments("<w:tbl><w:tr><w:tc><unknown>", "</unknown></w:tc></w:tr></w:tbl>")]
    [Arguments("<unknown>", "</unknown>")]
    public async Task ElementsWithoutAClassCount(string start, string end)
    {
        using var stream = Create(Repeat(start, 100_000) + Repeat(end, 100_000));
        using var document = WordprocessingDocument.Open(stream, false, Limit(256));

        await Assert.That(() => document.MainDocumentPart!.Document).Throws<InvalidDataException>();
    }

    [Test]
    public async Task ThereIsNoLimitUnlessItIsSet()
    {
        using var stream = Create(Tables(100));
        using var document = WordprocessingDocument.Open(stream, false);

        await Assert.That(document.MaxDepthInPart).IsEqualTo(0);
        await Assert.That(document.MainDocumentPart!.Document!.Descendants<Table>().Count()).IsEqualTo(100);
    }

    [Test]
    public async Task OtherPartsCanStillBeRead()
    {
        // A part is only looked at when it is read, so opening the document and reading another one works
        using var stream = Create(Tables(1_000), "<w:style w:styleId=\"One\"/>");
        using var document = WordprocessingDocument.Open(stream, false, Limit(256));

        await Assert.That(document.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Style>().Count()).IsEqualTo(1);
        await Assert.That(() => document.MainDocumentPart.Document).Throws<InvalidDataException>();
    }

    [Test]
    public async Task ANegativeLimitThrows()
    {
        using var stream = Create("<w:p/>");
        using var document = WordprocessingDocument.Open(stream, false, Limit(-1));

        await Assert.That(() => document.MainDocumentPart!.Document).Throws<ArgumentOutOfRangeException>();
    }

    [Test]
    public async Task ThePartReaderHasTheLimitOfThePackage()
    {
        using var stream = Create(Tables(1_000));
        using var document = WordprocessingDocument.Open(stream, false, Limit(256));

        await Assert.That(() => ReadAll(new(document.MainDocumentPart!))).Throws<InvalidDataException>();
        await Assert.That(() => LoadRoot(new(document.MainDocumentPart!))).Throws<InvalidDataException>();

        // Its own limit comes first, as with the characters
        await Assert.That(ReadAll(new(document.MainDocumentPart!, new OpenXmlPartReaderOptions
        {
            MaxDepthInPart = 5_000
        }))).IsGreaterThan(3_000);
    }

    static int ReadAll(OpenXmlPartReader reader)
    {
        using (reader)
        {
            var count = 0;
            while (reader.Read())
            {
                count++;
            }

            return count;
        }
    }

    static OpenXmlElement? LoadRoot(OpenXmlPartReader reader)
    {
        using (reader)
        {
            reader.Read();
            return reader.LoadCurrentElement();
        }
    }

    static string Repeat(string text, int count) => string.Concat(Enumerable.Repeat(text, count));

    static string Tables(int count) =>
        Repeat("<w:tbl><w:tr><w:tc>", count) + "<w:p><w:r><w:t>inner</w:t></w:r></w:p>" + Repeat("</w:tc></w:tr></w:tbl>", count);

    static MemoryStream Create(string body, string? styles = null)
    {
        const string main = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        var stream = new MemoryStream();

        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var part = document.AddMainDocumentPart();
            Feed(part, $"<w:document {main}><w:body>{body}</w:body></w:document>");
            if (styles is not null)
            {
                Feed(part.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {main}>{styles}</w:styles>");
            }
        }

        stream.Position = 0;
        return stream;

        static void Feed(OpenXmlPart part, string xml)
        {
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(xml));
            part.FeedData(content);
        }
    }
}
