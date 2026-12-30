using System.IO.Packaging;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Presentation;
using OfficeOpenXml.Wordprocessing;
using S = OfficeOpenXml.Spreadsheet;

// The package adds the part for the properties, such as the title, when it saves the first ones. The document has to know it from
// then on, as if it had been opened with it.
public class PropertiesPartTests
{
    [Test]
    public async Task PartIsThereAfterSaving()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.PackageProperties.Title = "title";
            await Assert.That(document.CoreFilePropertiesPart).IsNull();

            document.Save();
            var part = document.CoreFilePropertiesPart;
            await Assert.That(part!.Uri.OriginalString).IsEqualTo("/docProps/core.xml");
            await Assert.That(document.GetPartById(document.GetIdOfPart(part))).IsSameReferenceAs(part);

            document.PackageProperties.Title = "second";
            document.Save();
            await Assert.That(document.CoreFilePropertiesPart).IsSameReferenceAs(part);
        }

        await Assert.That(Read(stream)).IsEqualTo("second in 1 part");
    }

    [Test]
    public async Task SecondPartCannotBeAddedAfterSaving()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.PackageProperties.Title = "title";
            document.Save();
            await Assert.That(() => document.AddCoreFilePropertiesPart()).Throws<OpenXmlPackageException>();
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    [Test]
    public async Task SecondPartCannotBeAddedToWorkbookOrPresentation()
    {
        using var workbook = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        workbook.AddWorkbookPart().Workbook = new(new S.Sheets());
        workbook.PackageProperties.Title = "title";
        workbook.Save();
        await Assert.That(workbook.CoreFilePropertiesPart).IsNotNull();
        await Assert.That(() => workbook.AddCoreFilePropertiesPart()).Throws<OpenXmlPackageException>();

        using var presentation = PresentationDocument.Create(new MemoryStream(), PresentationDocumentType.Presentation);
        presentation.AddPresentationPart().Presentation = new Presentation();
        presentation.PackageProperties.Title = "title";
        presentation.Save();
        await Assert.That(presentation.CoreFilePropertiesPart).IsNotNull();
        await Assert.That(() => presentation.AddCoreFilePropertiesPart()).Throws<OpenXmlPackageException>();
    }

    [Test]
    public async Task PartCanBeAddedBeforeSaving()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.PackageProperties.Title = "title";
            var part = document.AddCoreFilePropertiesPart();
            document.Save();
            await Assert.That(document.CoreFilePropertiesPart).IsSameReferenceAs(part);
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    [Test]
    public async Task PartCanBeAddedAfterSavingWithoutProperties()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.Save();
            await Assert.That(document.CoreFilePropertiesPart).IsNull();

            // Whoever adds the part has to fill it, because the properties can't be read from an empty one
            var part = document.AddCoreFilePropertiesPart();
            using var content = new MemoryStream(
                """
                    <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
                      <dc:title>title</dc:title>
                    </cp:coreProperties>
                    """u8.ToArray());
            part.FeedData(content);
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    [Test]
    public async Task PartCanBeDeletedAfterSaving()
    {
        using var stream = new MemoryStream();
        using (var document = Create(stream))
        {
            document.PackageProperties.Title = "title";
            document.Save();
            await Assert.That(document.DeletePart(document.CoreFilePropertiesPart!)).IsTrue();
            await Assert.That(document.CoreFilePropertiesPart).IsNull();
        }

        await Assert.That(Read(stream)).IsEqualTo("null in 0 part");
    }

    [Test]
    public async Task PropertiesOfOpenedDocumentWithoutThem()
    {
        using var stream = new MemoryStream();
        using (Create(stream))
        {
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.PackageProperties.Title = "title";
            document.Save();
            await Assert.That(document.CoreFilePropertiesPart).IsNotNull();
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task CloneHasTheProperties(bool save)
    {
        var created = new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        using var stream = new MemoryStream();
        using (var document = Create(new MemoryStream()))
        {
            document.PackageProperties.Title = "title";
            document.PackageProperties.Created = created;
            if (save)
            {
                document.Save();
            }

            using var clone = document.Clone(stream);
            await Assert.That(clone.PackageProperties.Title).IsEqualTo("title");

            // One that is read from a file is in local time
            await Assert.That(clone.PackageProperties.Created!.Value.ToUniversalTime()).IsEqualTo(created);
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    [Test]
    public async Task PropertiesOfCloneAreItsOwn()
    {
        using var stream = new MemoryStream();
        using var document = Create(new MemoryStream());
        document.PackageProperties.Title = "title";
        using (var clone = document.Clone(stream))
        {
            clone.PackageProperties.Title = "clone";
        }

        await Assert.That(document.PackageProperties.Title).IsEqualTo("title");
        await Assert.That(Read(stream)).IsEqualTo("clone in 1 part");
    }

    [Test]
    public async Task PackageOfTheCaller()
    {
        using var stream = new MemoryStream();
        using (var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
        using (var document = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            Fill(document);
            document.PackageProperties.Title = "title";
            document.Save();
            await Assert.That(document.CoreFilePropertiesPart).IsNotNull();
            await Assert.That(() => document.AddCoreFilePropertiesPart()).Throws<OpenXmlPackageException>();
        }

        await Assert.That(Read(stream)).IsEqualTo("title in 1 part");
    }

    static string Read(Stream stream)
    {
        using var document = WordprocessingDocument.Open(stream, false);
        var count = document.Parts.Count(_ => _.OpenXmlPart is CoreFilePropertiesPart);
        return $"{document.PackageProperties.Title ?? "null"} in {count} part";
    }

    static WordprocessingDocument Create(Stream stream)
    {
        var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        Fill(document);
        return document;
    }

    static void Fill(WordprocessingDocument document)
        => document.AddMainDocumentPart().Document = new(new Body());
}
