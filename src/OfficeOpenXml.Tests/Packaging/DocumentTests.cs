#nullable enable

using System.IO.Packaging;
using OfficeOpenXml.Presentation;
using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Packaging.Tests;

/// <summary>
/// The types of document, and the ways to create and open them.
/// </summary>
public class DocumentTests
{
    public static IEnumerable<WordprocessingDocumentType> WordTypes => GetValues<WordprocessingDocumentType>();

    public static IEnumerable<SpreadsheetDocumentType> ExcelTypes => GetValues<SpreadsheetDocumentType>();

    public static IEnumerable<PresentationDocumentType> PowerPointTypes => GetValues<PresentationDocumentType>();

    [Test]
    [MethodDataSource(nameof(WordTypes))]
    public async Task WordTypeIsKept(WordprocessingDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, type))
        {
            document.AddMainDocumentPart().Document = new Document(new Body());
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);

            // Change it to the next type, which keeps the content
            var next = Next(WordTypes, type);
            var main = document.MainDocumentPart!;
            main.AddNewPart<HeaderPart>("header");
            main.AddExternalRelationship("urn:external", new Uri("http://localhost/"), "external");
            main.AddHyperlinkRelationship(new Uri("http://localhost/"), true, "link");
            document.ChangeDocumentType(next);

            await Assert.That(document.DocumentType).IsEqualTo(next);
            await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
            await Assert.That(document.MainDocumentPart.GetPartById("header")).IsTypeOf<HeaderPart>();
            await Assert.That(document.MainDocumentPart.GetExternalRelationship("external").RelationshipType).IsEqualTo("urn:external");
            await Assert.That(document.MainDocumentPart.HyperlinkRelationships.Single().Id).IsEqualTo("link");
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(Next(WordTypes, type));
            await Assert.That(document.MainDocumentPart!.HeaderParts).HasSingleItem();

            // The file can't be changed
            Assert.ThrowsExactly<IOException>(() => document.ChangeDocumentType(type));

            // but that doesn't matter if it's that type already
            document.ChangeDocumentType(document.DocumentType);
        }
    }

    [Test]
    [MethodDataSource(nameof(ExcelTypes))]
    public async Task ExcelTypeIsKept(SpreadsheetDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, type))
        {
            document.AddWorkbookPart().Workbook = new Workbook(new Sheets());
        }

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);

            document.ChangeDocumentType(Next(ExcelTypes, type));
            await Assert.That(document.WorkbookPart!.Workbook!.Sheets).IsNotNull();
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(Next(ExcelTypes, type));
        }
    }

    [Test]
    [MethodDataSource(nameof(PowerPointTypes))]
    public async Task PowerPointTypeIsKept(PresentationDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, type))
        {
            document.AddPresentationPart().Presentation = new Presentation.Presentation(new SlideIdList());
        }

        using (var document = PresentationDocument.Open(stream, true))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);

            // Media in the main part is kept too
            var media = document.CreateMediaDataPart(MediaDataPartType.Mp4);
            media.FeedData(new MemoryStream([1, 2]));
            var slide = document.PresentationPart!.AddNewPart<SlidePart>("slide");
            slide.AddVideoReferenceRelationship(media, "video");

            document.ChangeDocumentType(Next(PowerPointTypes, type));
            await Assert.That(document.PresentationPart!.Presentation!.SlideIdList).IsNotNull();
        }

        using (var document = PresentationDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(Next(PowerPointTypes, type));
            await Assert.That(document.PresentationPart!.GetPartById("slide").DataPartReferenceRelationships.Single().Id).IsEqualTo("video");
        }
    }

    [Test]
    public async Task ChangingTheTypeBeforeThereIsAMainPart()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.ChangeDocumentType(WordprocessingDocumentType.Template);
            document.AddMainDocumentPart().Document = new Document();
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(WordprocessingDocumentType.Template);
        }
    }

    [Test]
    public async Task FromPath()
    {
        var folder = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
        Directory.CreateDirectory(folder);
        try
        {
            var word = Path.Combine(folder, "a.docx");
            using (var document = WordprocessingDocument.Create(word, WordprocessingDocumentType.Document))
            {
                document.AddMainDocumentPart().Document = new Document(new Body());
            }

            using (var document = WordprocessingDocument.Open(word, false))
            {
                await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
            }

            var excel = Path.Combine(folder, "a.xlsx");
            using (var document = SpreadsheetDocument.Create(excel, SpreadsheetDocumentType.Workbook))
            {
                document.AddWorkbookPart().Workbook = new Workbook(new Sheets());
            }

            using (var document = SpreadsheetDocument.Open(excel, false))
            {
                await Assert.That(document.WorkbookPart!.Workbook!.Sheets).IsNotNull();
            }

            var powerPoint = Path.Combine(folder, "a.pptx");
            using (var document = PresentationDocument.Create(powerPoint, PresentationDocumentType.Presentation))
            {
                document.AddPresentationPart().Presentation = new Presentation.Presentation(new SlideIdList());
            }

            using (var document = PresentationDocument.Open(powerPoint, false))
            {
                await Assert.That(document.PresentationPart!.Presentation!.SlideIdList).IsNotNull();
            }
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Test]
    public async Task FromPackage()
    {
        using var word = new MemoryStream();
        using (var package = Package.Open(word, FileMode.Create))
        using (var document = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document(new Body());
        }

        using (var package = Package.Open(word))
        using (var document = WordprocessingDocument.Open(package))
        {
            await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
        }

        using var excel = new MemoryStream();
        using (var package = Package.Open(excel, FileMode.Create))
        using (var document = SpreadsheetDocument.Create(package, SpreadsheetDocumentType.Workbook))
        {
            document.AddWorkbookPart().Workbook = new Workbook(new Sheets());
        }

        using (var package = Package.Open(excel))
        using (var document = SpreadsheetDocument.Open(package))
        {
            await Assert.That(document.WorkbookPart!.Workbook!.Sheets).IsNotNull();
        }

        using var powerPoint = new MemoryStream();
        using (var package = Package.Open(powerPoint, FileMode.Create))
        using (var document = PresentationDocument.Create(package, PresentationDocumentType.Presentation))
        {
            document.AddPresentationPart().Presentation = new Presentation.Presentation(new SlideIdList());
        }

        using (var package = Package.Open(powerPoint))
        using (var document = PresentationDocument.Open(package))
        {
            await Assert.That(document.PresentationPart!.Presentation!.SlideIdList).IsNotNull();
        }
    }

    [Test]
    public async Task PackageParts()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document();
            document.AddCoreFilePropertiesPart();
            document.AddExtendedFilePropertiesPart();
            document.AddCustomFilePropertiesPart();
            document.AddDigitalSignatureOriginPart();
            document.AddQuickAccessToolbarCustomizationsPart();
            document.AddRibbonExtensibilityPart();
            document.AddRibbonAndBackstageCustomizationsPart();
            document.AddWebExTaskpanesPart();
            document.AddLabelInfoPart();
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.CoreFilePropertiesPart).IsNotNull();
            await Assert.That(document.ExtendedFilePropertiesPart).IsNotNull();
            await Assert.That(document.CustomFilePropertiesPart).IsNotNull();
            await Assert.That(document.DigitalSignatureOriginPart).IsNotNull();
            await Assert.That(document.QuickAccessToolbarCustomizationsPart).IsNotNull();
            await Assert.That(document.RibbonExtensibilityPart).IsNotNull();
            await Assert.That(document.RibbonAndBackstageCustomizationsPart).IsNotNull();
            await Assert.That(document.WebExTaskpanesPart).IsNotNull();
            await Assert.That(document.LabelInfoPart).IsNotNull();
            await Assert.That(document.ThumbnailPart).IsNull();
        }
    }

    [Test]
    [MethodDataSource(nameof(MediaTypes))]
    public async Task MediaTypesAreKnown(MediaDataPartType type)
    {
        using var stream = new MemoryStream();
        using var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation);

        var media = document.CreateMediaDataPart(type);

        await Assert.That(media.ContentType).Matches("^(audio|video)/[a-z0-9-]+$");
        await Assert.That(Path.GetExtension(media.Uri.ToString())).IsNotEmpty();
    }

    public static IEnumerable<MediaDataPartType> MediaTypes => GetValues<MediaDataPartType>();

    static IEnumerable<T> GetValues<T>()
        where T : struct, Enum =>
        Enum.GetValues(typeof(T)).Cast<T>();

    static T Next<T>(IEnumerable<T> all, T value)
        where T : struct, Enum
    {
        var values = all.ToList();
        return values[(values.IndexOf(value) + 1) % values.Count];
    }
}
