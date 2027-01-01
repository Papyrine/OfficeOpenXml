using S = OfficeOpenXml.Spreadsheet;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Writing the same document again gives the same bytes. System.IO.Packaging gives relationships random IDs, puts the
/// properties in a part with a random name, and each entry of the zip file has the time when it was created.
/// </summary>
public class SameBytesTests
{
    const string coreRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    static readonly Uri uri = new("https://example.com/");
    static readonly DateTime created = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);

    // A time in a zip file is a multiple of two seconds
    static Task WaitForAnotherTime() => Task.Delay(2100);

    [Test]
    public async Task Created()
    {
        Func<byte[]>[] creates =
        [
            CreateWord,
            CreateWordInFile,
            CreateWordWithSave,
            CreateWorkbook,
            CreatePresentation,
        ];

        var first = creates.Select(_ => _()).ToList();
        await WaitForAnotherTime();
        var second = creates.Select(_ => _()).ToList();

        for (var index = 0; index < creates.Length; index++)
        {
            await AssertSame(second[index], first[index]);
            await AssertFixedHeaders(first[index]);
        }
    }

    [Test]
    public async Task Edited()
    {
        // As another library writes it, with the current time
        var original = WithTime(CreateWord(), new(2024, 5, 6, 7, 8, 10, TimeSpan.Zero));

        var first = Edit();
        await WaitForAnotherTime();
        await AssertSame(Edit(), first);
        await AssertFixedHeaders(first);

        byte[] Edit()
        {
            using var stream = Expandable(original);
            using (var document = WordprocessingDocument.Open(stream, true))
            {
                var main = document.MainDocumentPart!;
                main.Document!.Body!.AppendChild(new W.Paragraph());
                main.AddNewPart<HeaderPart>().Header = new();
                document.PackageProperties.Subject = "subject";
            }

            return stream.ToArray();
        }
    }

    [Test]
    public async Task Cloned()
    {
        var bytes = CreateWord();

        var first = Clone();
        await WaitForAnotherTime();
        await AssertSame(Clone(), first);

        byte[] Clone()
        {
            using var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Open(new MemoryStream(bytes), false))
            using (document.Clone(stream, true))
            {
            }

            return stream.ToArray();
        }
    }

    // The bytes that were written so far, while the document is still open
    [Test]
    public async Task Saved()
    {
        var first = Save();
        await WaitForAnotherTime();
        await AssertSame(Save(), first);
        await AssertFixedHeaders(first);

        static byte[] Save()
        {
            using var stream = new MemoryStream();
            using var document = Create(stream);
            document.Save();
            return stream.ToArray();
        }
    }

    // On .NET Framework, the package reads the headers of a part when it is first used, which can be after they were changed
    [Test]
    public async Task PartsCanBeReadAfterSaving()
    {
        using var stream = Expandable(WithTime(CreateWord(), new(2024, 5, 6, 7, 8, 10, TimeSpan.Zero)));
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var main = document.MainDocumentPart!;
            main.Document!.Body!.AppendChild(new W.Paragraph(new W.Run(new W.Text("added"))));
            document.Save();

            await Assert.That(main.StyleDefinitionsPart!.Styles!.ChildElements.Count).IsEqualTo(1);
            main.StyleDefinitionsPart.Styles.AppendChild(new W.Style());
            document.Save();
            await Assert.That(main.HeaderParts.Single().Header).IsNotNull();
            main.HeaderParts.Single().Header!.AppendChild(new W.Paragraph());
        }

        await AssertFixedHeaders(stream.ToArray());

        using var reopened = WordprocessingDocument.Open(stream, false);
        var saved = reopened.MainDocumentPart!;
        await Assert.That(saved.Document!.InnerText).EndsWith("added");
        await Assert.That(saved.StyleDefinitionsPart!.Styles!.ChildElements.Count).IsEqualTo(2);
        await Assert.That(saved.HeaderParts.Single().Header!.ChildElements.Count).IsEqualTo(1);
        await Assert.That(reopened.PackageProperties.Title).IsEqualTo("title");
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task UnchangedDocumentIsNotWritten(bool read)
    {
        var original = WithTime(CreateWord(), new(2024, 5, 6, 7, 8, 10, TimeSpan.Zero));
        using var stream = Expandable(original);

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            if (read)
            {
                await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsNotEmpty();
                await Assert.That(document.PackageProperties.Title).IsEqualTo("title");
            }
        }

        await AssertSame(stream.ToArray(), original);
    }

    [Test]
    public async Task CommentOfTheZipFileIsKept()
    {
        const string comment = "Longer than the 22 bytes of the record in front of it";

        using var stream = Expandable(CreateWord());
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.CreateEntry("other.txt").LastWriteTime = new(2024, 5, 6, 7, 8, 10, TimeSpan.Zero);
        }

        // .NET Framework has no property for it
        var bytes = stream.ToArray();
        bytes[^2] = (byte) comment.Length;
        bytes = [..bytes, ..Encoding.ASCII.GetBytes(comment)];

        using var commented = Expandable(bytes);
        ZipHeaders.Normalize(commented);

        var normalized = commented.ToArray();
        await AssertFixedHeaders(normalized);
        await Assert.That(Encoding.ASCII.GetString(normalized)).EndsWith(comment);
    }

    [Test]
    public async Task OtherFilesAreLeftAsTheyAre()
    {
        var zip = WithTime(CreateWord(), new(2024, 5, 6, 7, 8, 10, TimeSpan.Zero));
        var directory = BitConverter.ToInt32(zip, zip.Length - 6);

        // Files of more than 4 GB have their positions elsewhere
        var large = zip.ToArray();
        SyncFill(large, large.Length - 6, 4);
        var largeEntry = zip.ToArray();
        SyncFill(largeEntry, directory + 42, 4);
        var damaged = zip.ToArray();
        damaged[directory] = 0;

        byte[][] files =
        [
            [],
            [1, 2, 3],
            new byte[100],
            zip.Take(zip.Length - 1).ToArray(),
            large,
            largeEntry,
            damaged,
        ];

        foreach (var file in files)
        {
            using var stream = Expandable(file);
            stream.Position = file.Length / 2;
            ZipHeaders.Normalize(stream);

            await AssertSame(stream.ToArray(), file);
            await Assert.That(stream.Position).IsEqualTo(file.Length / 2);
        }

        static void SyncFill(byte[] bytes, int index, int count)
        {
            for (var offset = 0; offset < count; offset++)
            {
                bytes[index + offset] = 0xFF;
            }
        }
    }

    // What a zip file has when it was written on Unix, and what is only there for DOS
    [Test]
    public async Task OperatingSystemIsRemoved()
    {
        var bytes = CreateWord();
        var entry = BitConverter.ToInt32(bytes, bytes.Length - 6);
        bytes[entry + 5] = 3;
        bytes[entry + 38] = 0x20;
        bytes[entry + 40] = 0xA4;
        bytes[entry + 41] = 0x81;

        using var stream = Expandable(bytes);
        ZipHeaders.Normalize(stream);

        await AssertFixedHeaders(stream.ToArray());
        await Assert.That((int) stream.ToArray()[entry + 38]).IsEqualTo(0x20);
    }

    [Test]
    public async Task PropertiesAreWhereOfficeHasThem()
    {
        using var stream = Expandable(CreateWord());

        await Assert.That(PropertyParts(stream)).IsEquivalentTo(["/docProps/core.xml"], CollectionOrdering.Matching);

        using var document = WordprocessingDocument.Open(stream, false);
        await Assert.That(document.CoreFilePropertiesPart!.Uri.OriginalString).IsEqualTo("/docProps/core.xml");
        await Assert.That(document.PackageProperties.Title).IsEqualTo("title");
        await Assert.That(document.PackageProperties.Created!.Value.ToUniversalTime()).IsEqualTo(created);
        await Assert.That(new OpenXmlValidator().Validate(document)).IsEmpty();
    }

    [Test]
    public async Task PropertiesWithoutValuesHaveNoPart()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream, title: null))
        {
            await Assert.That(document.PackageProperties.Title).IsNull();
            document.PackageProperties.Title = null;
            document.PackageProperties.Created = null;
        }

        await Assert.That(PropertyParts(stream)).IsEmpty();
    }

    [Test]
    public async Task PropertiesStayInTheirPart()
    {
        const string existing = "/package/services/metadata/core-properties/0123456789abcdef0123456789abcdef.psmdcp";
        using var stream = new MemoryStream();
        using (var document = Create(stream, title: null))
        {
            document.Save();
        }

        using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
        {
            // ReSharper disable once RedundantSuppressNullableWarningExpression
            var part = package.CreatePart(new(existing, UriKind.Relative), "application/vnd.openxmlformats-package.core-properties+xml")!;
            package.CreateRelationship(part.Uri, TargetMode.Internal, coreRelationship, "core");
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write("""<coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>""");
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.PackageProperties.Title = "changed";
        }

        await Assert.That(PropertyParts(stream)).IsEquivalentTo([existing], CollectionOrdering.Matching);
        await Assert.That(Title(stream)).IsEqualTo("changed");
    }

    // One that a document has but doesn't refer to, so it can't be used
    [Test]
    public async Task PropertiesGetAnotherNameWhenTheirsIsUsed()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream, title: null))
        {
            document.Save();
        }

        using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
        {
            package.CreatePart(new("/docProps/core.xml", UriKind.Relative), "application/xml");
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.PackageProperties.Title = "changed";
        }

        await Assert.That(PropertyParts(stream)).IsEquivalentTo(["/docProps/core1.xml"], CollectionOrdering.Matching);
        await Assert.That(Title(stream)).IsEqualTo("changed");
    }

    [Test]
    public async Task PropertiesUseThePartThatWasAdded()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.AddCoreFilePropertiesPart();
        }

        await Assert.That(PropertyParts(stream)).HasSingleItem();
        await Assert.That(Title(stream)).IsEqualTo("title");
    }

    [Test]
    public async Task PropertiesCanBeSetAgainAfterSavingAndRemovingThem()
    {
        using var stream = Expandable(CreateWord());
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.PackageProperties.Title = "second";
            document.Save();
            document.PackageProperties.Title = "third";
            document.Save();
        }

        await Assert.That(PropertyParts(stream)).IsEquivalentTo(["/docProps/core.xml"], CollectionOrdering.Matching);
        await Assert.That(Title(stream)).IsEqualTo("third");

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.DeletePart(document.CoreFilePropertiesPart!);
            document.PackageProperties.Title = "fourth";
        }

        await Assert.That(PropertyParts(stream)).IsEquivalentTo(["/docProps/core.xml"], CollectionOrdering.Matching);
        await Assert.That(Title(stream)).IsEqualTo("fourth");
    }

    static string? Title(Stream stream)
    {
        using var document = WordprocessingDocument.Open(stream, false);
        return document.PackageProperties.Title;
    }

    static List<string> PropertyParts(Stream stream)
    {
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        return package.GetRelationshipsByType(coreRelationship)
            .Select(_ => PackUriHelper.ResolvePartUri(_.SourceUri, _.TargetUri).OriginalString)
            .ToList();
    }

    static WordprocessingDocument Create(Stream stream, string? title = "title")
    {
        var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        Fill(document, title);
        return document;
    }

    static void Fill(WordprocessingDocument document, string? title)
    {
        var main = document.AddMainDocumentPart();
        var link = main.AddHyperlinkRelationship(uri, true);
        main.Document = new(new W.Body(new W.Paragraph(new W.Hyperlink(new W.Run(new W.Text("text")))
        {
            Id = link.Id
        })));
        main.AddNewPart<StyleDefinitionsPart>().Styles = new(new W.DocDefaults());
        main.AddNewPart<HeaderPart>().Header = new();

        if (title is not null)
        {
            document.PackageProperties.Title = title;
            document.PackageProperties.Created = created;
        }
    }

    static byte[] CreateWord()
    {
        using var stream = new MemoryStream();
        using (Create(stream))
        {
        }

        return stream.ToArray();
    }

    static byte[] CreateWordWithSave()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.Save();
            document.MainDocumentPart!.Document!.Body!.AppendChild(new W.Paragraph());
            document.MainDocumentPart.AddNewPart<FooterPart>().Footer = new();
        }

        return stream.ToArray();
    }

    static byte[] CreateWordInFile()
    {
        using var file = TempFile.Create();
        using (var document = WordprocessingDocument.Create(file.Path, WordprocessingDocumentType.Document))
        {
            Fill(document, "title");
        }

        return File.ReadAllBytes(file.Path);
    }

    static byte[] CreateWorkbook()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new(new S.Sheets());
            for (var id = 1u; id <= 3; id++)
            {
                var worksheet = workbook.AddNewPart<WorksheetPart>();
                worksheet.Worksheet = new(new S.SheetData());
                worksheet.AddHyperlinkRelationship(uri, true);
                worksheet.AddExternalRelationship("urn:external", uri);
                workbook.Workbook.Sheets!.AppendChild(new S.Sheet
                {
                    Id = workbook.GetIdOfPart(worksheet),
                    Name = $"Sheet{id}",
                    SheetId = id
                });
            }
        }

        return stream.ToArray();
    }

    static byte[] CreatePresentation()
    {
        using var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
        {
            var presentation = document.AddPresentationPart();
            presentation.Presentation = new();
            var slide = presentation.AddNewPart<SlidePart>();
            slide.Slide = new();
            slide.AddImagePart(ImagePartType.Png).FeedData(new MemoryStream([1, 2, 3]));
            var media = document.CreateMediaDataPart(MediaDataPartType.Wav);
            media.FeedData(new MemoryStream([1, 2, 3]));
            slide.AddAudioReferenceRelationship(media);
        }

        return stream.ToArray();
    }

    // One made from an array has a fixed size
    static MemoryStream Expandable(byte[] bytes)
    {
        var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        return stream;
    }

    static byte[] WithTime(byte[] bytes, DateTimeOffset time)
    {
        using var source = new ZipArchive(new MemoryStream(bytes));
        using var stream = new MemoryStream();
        using (var target = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                var copy = target.CreateEntry(entry.FullName);
                copy.LastWriteTime = time;
                using var from = entry.Open();
                using var to = copy.Open();
                from.CopyTo(to);
            }
        }

        return stream.ToArray();
    }

    static async Task AssertSame(byte[] actual, byte[] expected) =>
        await Assert.That(Convert.ToBase64String(actual)).IsEqualTo(Convert.ToBase64String(expected));

    // Reads the headers themselves, because ZipArchive only has the time of an entry from one of the two places
    internal static async Task AssertFixedHeaders(byte[] bytes)
    {
        const int time = 0x00210000;
        var end = bytes.Length - 22;
        while (BitConverter.ToInt32(bytes, end) != 0x06054B50 || BitConverter.ToUInt16(bytes, end + 20) != bytes.Length - end - 22)
        {
            end--;
        }

        var index = BitConverter.ToInt32(bytes, end + 16);
        for (var count = BitConverter.ToUInt16(bytes, end + 10); count > 0; count--)
        {
            await Assert.That(BitConverter.ToInt32(bytes, index)).IsEqualTo(0x02014B50);
            await Assert.That((int) bytes[index + 5]).IsEqualTo(0);
            await Assert.That(BitConverter.ToInt32(bytes, index + 12)).IsEqualTo(time);
            await Assert.That((int) BitConverter.ToUInt16(bytes, index + 40)).IsEqualTo(0);

            var entry = BitConverter.ToInt32(bytes, index + 42);
            await Assert.That(BitConverter.ToInt32(bytes, entry)).IsEqualTo(0x04034B50);
            await Assert.That(BitConverter.ToInt32(bytes, entry + 10)).IsEqualTo(time);

            index += 46 + BitConverter.ToUInt16(bytes, index + 28) + BitConverter.ToUInt16(bytes, index + 30) + BitConverter.ToUInt16(bytes, index + 32);
        }

        await Assert.That(index).IsEqualTo(end);

        using var archive = new ZipArchive(new MemoryStream(bytes));
        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            await stream.CopyToAsync(Stream.Null);
        }
    }
}
