using Presentation = OfficeOpenXml.Presentation;
using Spreadsheet = OfficeOpenXml.Spreadsheet;
using Wordprocessing = OfficeOpenXml.Wordprocessing;

/// <summary>
/// What a document was opened on has everything as soon as it was saved, not only once the document is closed. On .NET
/// Framework, System.IO.Packaging left the last bytes of some parts out until then, and those couldn't be read.
/// </summary>
public class ReadAfterSaveTests
{
    [Test]
    [Arguments("docx", false)]
    [Arguments("docx", true)]
    [Arguments("xlsx", false)]
    [Arguments("xlsx", true)]
    [Arguments("pptx", false)]
    [Arguments("pptx", true)]
    public async Task CreatedDocument(string extension, bool isFile)
    {
        using var file = TemporaryFile.Create();
        using var stream = new MemoryStream();
        List<string> saved;

        using (var document = Create(extension, isFile ? file.Path : null, stream))
        {
            AddPart(document);
            document.Save();
            saved = await ReadParts(Bytes(document));
            await Assert.That(saved.Count(IsAddedPart)).IsEqualTo(1);

            // Nothing was changed
            document.Save();
            await Assert.That(await ReadParts(Bytes(document))).IsEquivalentTo(saved, CollectionOrdering.Matching);

            AddPart(document);
            document.Save();
            saved = await ReadParts(Bytes(document));
            await Assert.That(saved.Count(IsAddedPart)).IsEqualTo(2);

            document.PackageProperties.Title = "title";
            AddPart(document);
            document.Save();
            saved = await ReadParts(Bytes(document));
            await Assert.That(saved.Count(IsAddedPart)).IsEqualTo(3);
        }

        var closed = isFile ? File.ReadAllBytes(file.Path) : stream.ToArray();
        await Assert.That(await ReadParts(closed)).IsEquivalentTo(saved, CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("docx")]
    [Arguments("xlsx")]
    [Arguments("pptx")]
    public async Task ChangeAfterSave(string extension)
    {
        using var stream = new MemoryStream();

        using (var document = Create(extension, null, stream))
        {
            AddPart(document);
            document.Save();
            AddPart(document);
        }

        var parts = await ReadParts(stream.ToArray());
        await Assert.That(parts.Count(IsAddedPart)).IsEqualTo(2);
    }

    // The part for the relationships of the main part doesn't exist before
    [Test]
    public Task FirstPartOfAPart() =>
        ChangeOpened(_ => AddPart(_));

    [Test]
    public Task FirstLinkOfAPart() =>
        ChangeOpened(_ => _.MainDocumentPart!.AddHyperlinkRelationship(new("https://example.com/"), true));

    [Test]
    public Task RootThatWasNotRead() =>
        ChangeOpened(_ => _.MainDocumentPart!.Document = new(new Wordprocessing.Body(new Wordprocessing.Paragraph())));

    [Test]
    public Task RootThatWasRead() =>
        ChangeOpened(_ => _.MainDocumentPart!.Document!.Body!.AppendChild(new Wordprocessing.Paragraph()));

    // The writer flushes the stream before it closes it
    [Test]
    public Task StreamOfAPart() =>
        ChangeOpened(_ =>
        {
            using var writer = new StreamWriter(_.MainDocumentPart!.GetStream(FileMode.Create));
            writer.Write(new Wordprocessing.Document(new Wordprocessing.Body(new Wordprocessing.Paragraph())).OuterXml);
        });

    [Test]
    public Task RelationshipsThatWereRemoved() =>
        ChangeOpened(_ =>
        {
            AddPart(_);
            _.Save();
            _.MainDocumentPart!.DeleteParts(_.MainDocumentPart.HeaderParts.ToList());
            _.Save();
            AddPart(_);
        });

    static async Task ChangeOpened(Action<WordprocessingDocument> change)
    {
        using var stream = new MemoryStream();

        using (Create("docx", null, stream))
        {
        }

        var before = await ReadParts(stream.ToArray());
        List<string> saved;

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            change(document);
            document.Save();
            saved = await ReadParts(stream.ToArray());
        }

        await Assert.That(saved).IsNotEquivalentTo(before);
        await Assert.That(await ReadParts(stream.ToArray())).IsEquivalentTo(saved, CollectionOrdering.Matching);
    }

#if NETFRAMEWORK
    // On .NET, a package that was passed in is only written when it is closed
    [Test]
    public async Task PackageThatWasPassedIn()
    {
        using var stream = new MemoryStream();
        using var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite);
        using var document = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document);
        document.AddMainDocumentPart().Document = new(new Wordprocessing.Body());
        AddPart(document);
        document.Save();

        var saved = await ReadParts(stream.ToArray());
        await Assert.That(saved.Count(IsAddedPart)).IsEqualTo(1);
    }

    // Making the relationships readable after Save would throw in an AppDomain without evidence, and lose the document
    [Test]
    public async Task ManyLinksWithoutIsolatedStorage()
    {
        var domain = AppDomain.CreateDomain("ManyLinks", new());
        var writer = (LinkWriter) domain.CreateInstanceAndUnwrap(typeof(LinkWriter).Assembly.FullName, typeof(LinkWriter).FullName);
        var bytes = writer.Run();
        AppDomain.Unload(domain);

        var parts = await ReadParts(bytes);

        await Assert.That(parts.Single(_ => _.StartsWith("/word/_rels/document.xml.rels", StringComparison.Ordinal)).Length)
            .IsGreaterThan(12_000_000);
    }

    public class LinkWriter : MarshalByRefObject
    {
        // More than 12 MB of relationships
        public byte[] Run()
        {
            using var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                main.Document = new(new Wordprocessing.Body());
                for (var i = 0; i < 1200; i++)
                {
                    main.AddHyperlinkRelationship(new($"https://example.com/{i}/{new string('a', 10_000)}"), true);
                }

                document.Save();
            }

            return stream.ToArray();
        }
    }

    // On .NET, saving opens the package again, which always writes it
    [Test]
    [MethodDataSource(nameof(Documents))]
    public async Task SavingAnUnchangedDocumentKeepsItsBytes(string name)
    {
        using var stream = (MemoryStream) GetStream(name, isEditable: true);
        var before = stream.ToArray();

        using var document = OpenDocument(stream, name);
        _ = document.GetAllParts().Count();
        document.Save();
        document.Save();

        await Assert.That(stream.ToArray().SequenceEqual(before)).IsTrue();
    }

    public static IEnumerable<string> Documents() =>
        [TestFiles.Document, TestFiles.Spreadsheet, TestFiles.Presentation];

    static OpenXmlPackage OpenDocument(Stream stream, string name) =>
        Path.GetExtension(name) switch
        {
            ".docx" => WordprocessingDocument.Open(stream, true),
            ".xlsx" => SpreadsheetDocument.Open(stream, true),
            _ => PresentationDocument.Open(stream, true),
        };
#endif

    static OpenXmlPackage Create(string extension, string? path, Stream stream)
    {
        switch (extension)
        {
            case "docx":
                var word = path is null ?
                    WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document) :
                    WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
                word.AddMainDocumentPart().Document = new(new Wordprocessing.Body());
                return word;
            case "xlsx":
                var spreadsheet = path is null ?
                    SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook) :
                    SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
                spreadsheet.AddWorkbookPart().Workbook = new(new Spreadsheet.Sheets());
                return spreadsheet;
            default:
                var presentation = path is null ?
                    PresentationDocument.Create(stream, PresentationDocumentType.Presentation) :
                    PresentationDocument.Create(path, PresentationDocumentType.Presentation);
                presentation.AddPresentationPart().Presentation = new();
                return presentation;
        }
    }

    // Each part has a relationship of its own too
    static void AddPart(OpenXmlPackage document)
    {
        OpenXmlPart part;

        switch (document)
        {
            case WordprocessingDocument word:
                var header = word.MainDocumentPart!.AddNewPart<HeaderPart>();
                header.Header = new(new Wordprocessing.Paragraph());
                part = header;
                break;
            case SpreadsheetDocument spreadsheet:
                var workbook = spreadsheet.WorkbookPart!;
                var worksheet = workbook.AddNewPart<WorksheetPart>();
                worksheet.Worksheet = new(new Spreadsheet.SheetData());
                var sheets = workbook.Workbook!.Sheets!;
                var number = (uint) sheets.ChildElements.Count + 1;
                sheets.AppendChild(new Spreadsheet.Sheet { Name = $"Sheet{number}", SheetId = number, Id = workbook.GetIdOfPart(worksheet) });
                part = worksheet;
                break;
            default:
                var slide = ((PresentationDocument) document).PresentationPart!.AddNewPart<SlidePart>();
                slide.Slide = new();
                part = slide;
                break;
        }

        part.AddHyperlinkRelationship(new("https://example.com/"), true);
    }

    static bool IsAddedPart(string part) =>
        part.StartsWith("/word/header", StringComparison.Ordinal) ||
        part.StartsWith("/xl/worksheets/sheet", StringComparison.Ordinal) ||
        part.StartsWith("/ppt/slides/slide", StringComparison.Ordinal);

    // A file can't be opened again while the document is open
    static byte[] Bytes(OpenXmlPackage document)
    {
        var stream = document.Features.GetRequired<IPackageStreamFeature>().Stream;
        var position = stream.Position;
        stream.Position = 0;

        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        stream.Position = position;
        return copy.ToArray();
    }

    // Reads everything twice, because System.IO.Packaging and ZipArchive don't notice the same mistakes
    static async Task<List<string>> ReadParts(byte[] bytes)
    {
        using var archive = new ZipArchive(new MemoryStream(bytes));

        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            await stream.CopyToAsync(copy);
            await Assert.That(copy.Length).IsEqualTo(entry.Length).Because(entry.FullName);
        }

        using var package = Package.Open(new MemoryStream(bytes), FileMode.Open, FileAccess.Read);
        var parts = new List<string>();

        foreach (var part in package.GetParts())
        {
            using var reader = new StreamReader(part.GetStream(FileMode.Open, FileAccess.Read));
            parts.Add($"{part.Uri} {part.ContentType} {await reader.ReadToEndAsync()}");
        }

        return parts;
    }
}
