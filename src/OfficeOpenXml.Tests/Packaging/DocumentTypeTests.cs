using OfficeOpenXml.Presentation;
using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Wordprocessing;
using Wordprocessing = OfficeOpenXml.Wordprocessing;

/// <summary>
/// The types of document, and the ways to create and open them.
/// </summary>
public class DocumentTypeTests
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
            document.AddMainDocumentPart().Document = new(new Body());
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);

            // Change it to the next type, which keeps the content
            var next = Next(WordTypes, type);
            var main = document.MainDocumentPart!;
            main.AddNewPart<HeaderPart>("header");
            main.AddExternalRelationship("urn:external", new("http://localhost/"), "external");
            main.AddHyperlinkRelationship(new("http://localhost/"), true, "link");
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
            document.AddWorkbookPart().Workbook = new(new Sheets());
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
            document.AddPresentationPart().Presentation = new(new SlideIdList());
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
            document.AddMainDocumentPart().Document = new();
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(WordprocessingDocumentType.Template);
        }
    }

    /// <summary>
    /// The type can be changed before the document is saved, and also while it is created.
    /// </summary>
    [Test]
    public async Task ChangingTheTypeKeepsUnsavedChanges()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body(CreateParagraph("created ")));
            document.ChangeDocumentType(WordprocessingDocumentType.Template);
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo("created ");

            var root = document.MainDocumentPart.Document;
            root.Body!.AppendChild(CreateParagraph("changed before "));
            document.ChangeDocumentType(WordprocessingDocumentType.Document);

            // The elements that the caller already has still belong to the document
            await Assert.That(document.MainDocumentPart!.Document).IsSameReferenceAs(root);
            root.Body!.AppendChild(CreateParagraph("changed after"));
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(WordprocessingDocumentType.Document);
            await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo("created changed before changed after");
        }
    }

    /// <summary>
    /// Changing the type doesn't save the elements, so without automatic saving, changes stay out of the file until they
    /// are saved.
    /// </summary>
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ChangingTheTypeWithoutAutoSave(bool save)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new(new Body(CreateParagraph("old")));
        }

        using (var document = WordprocessingDocument.Open(stream, true, new() { AutoSave = false }))
        {
            var root = document.MainDocumentPart!.Document!;
            root.Body!.AppendChild(CreateParagraph(" and new"));
            document.ChangeDocumentType(WordprocessingDocumentType.Template);
            await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo("old and new");

            if (save)
            {
                root.Save();
            }
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(WordprocessingDocumentType.Template);
            await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo(save ? "old and new" : "old");
        }
    }

    [Test]
    [MethodDataSource(nameof(WordTypes))]
    public async Task WordOnlyKeepsMacrosInTypesWithMacros(WordprocessingDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.MacroEnabledDocument))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body());
            AddMacros(main).AddNewPart<VbaDataPart>().FeedData(new MemoryStream([1, 2, 3]));

            // The building blocks have macros of their own
            var glossary = main.AddNewPart<GlossaryDocumentPart>();
            glossary.GlossaryDocument = new();
            AddMacros(glossary);
        }

        var kept = type is WordprocessingDocumentType.MacroEnabledDocument or WordprocessingDocumentType.MacroEnabledTemplate;

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.ChangeDocumentType(type);

            var main = document.MainDocumentPart!;
            await Assert.That(main.VbaProjectPart is not null).IsEqualTo(kept);
            await Assert.That(main.GlossaryDocumentPart!.VbaProjectPart is not null).IsEqualTo(kept);
            await Assert.That(main.Document!.Body).IsNotNull();
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);
            await Assert.That(document.MainDocumentPart!.GlossaryDocumentPart!.GlossaryDocument).IsNotNull();
        }

        await Assert.That(MacroPartCount(stream)).IsEqualTo(kept ? 3 : 0);
    }

    [Test]
    [MethodDataSource(nameof(ExcelTypes))]
    public async Task ExcelOnlyKeepsMacrosInTypesWithMacros(SpreadsheetDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new(new Sheets());
            AddMacros(workbook);
        }

        var kept = type is SpreadsheetDocumentType.MacroEnabledWorkbook or SpreadsheetDocumentType.MacroEnabledTemplate or SpreadsheetDocumentType.AddIn;

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            document.ChangeDocumentType(type);

            await Assert.That(document.WorkbookPart!.VbaProjectPart is not null).IsEqualTo(kept);
            await Assert.That(document.WorkbookPart.Workbook!.Sheets).IsNotNull();
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);
        }

        await Assert.That(MacroPartCount(stream)).IsEqualTo(kept ? 1 : 0);
    }

    [Test]
    [MethodDataSource(nameof(PowerPointTypes))]
    public async Task PowerPointOnlyKeepsMacrosInTypesWithMacros(PresentationDocumentType type)
    {
        using var stream = new MemoryStream();
        using (var document = PresentationDocument.Create(stream, PresentationDocumentType.MacroEnabledPresentation))
        {
            var presentation = document.AddPresentationPart();
            presentation.Presentation = new(new SlideIdList());
            AddMacros(presentation);
        }

        var kept = type is PresentationDocumentType.MacroEnabledPresentation
            or PresentationDocumentType.MacroEnabledTemplate
            or PresentationDocumentType.MacroEnabledSlideshow
            or PresentationDocumentType.AddIn;

        using (var document = PresentationDocument.Open(stream, true))
        {
            document.ChangeDocumentType(type);

            await Assert.That(document.PresentationPart!.VbaProjectPart is not null).IsEqualTo(kept);
            await Assert.That(document.PresentationPart.Presentation!.SlideIdList).IsNotNull();
        }

        using (var document = PresentationDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);
        }

        await Assert.That(MacroPartCount(stream)).IsEqualTo(kept ? 1 : 0);
    }

    /// <summary>
    /// The macros are deleted, but [Content_Types].xml still names their content type and the old type of the main part.
    /// Those are the defaults for the extensions "bin" and "xml", and System.IO.Packaging has no way to remove a default.
    /// </summary>
    [Test]
    public async Task ContentTypesOfMacrosStayDeclared()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.MacroEnabledDocument))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body());
            AddMacros(main);
            document.ChangeDocumentType(WordprocessingDocumentType.Document);
        }

        using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
        using var entry = zip.GetEntry("[Content_Types].xml")!.Open();
        var declared = XDocument.Load(entry).Root!
            .Elements()
            .Select(_ => $"{_.Name.LocalName} {(string?) _.Attribute("Extension") ?? (string?) _.Attribute("PartName")}: {(string?) _.Attribute("ContentType")}")
            .OrderBy(_ => _, StringComparer.Ordinal)
            .ToList();

        await Assert.That(declared).IsEquivalentTo(
            [
                "Default bin: application/vnd.ms-office.vbaProject",
                "Default rels: application/vnd.openxmlformats-package.relationships+xml",
                "Default xml: application/vnd.ms-word.document.macroEnabled.main+xml",
                "Override /word/document2.xml: application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
            ],
            CollectionOrdering.Matching);
    }

    static Wordprocessing.Paragraph CreateParagraph(string text) =>
        new(new Wordprocessing.Run(new Wordprocessing.Text(text)));

    static VbaProjectPart AddMacros(OpenXmlPartContainer container)
    {
        var project = container.AddNewPart<VbaProjectPart>();
        project.FeedData(new MemoryStream([1, 2, 3]));
        return project;
    }

    // What the package itself says, which is what Office goes by
    static int MacroPartCount(Stream stream)
    {
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        return package.GetParts().Count(_ => _.ContentType.Contains("vba"));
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
                document.AddMainDocumentPart().Document = new(new Body());
            }

            using (var document = WordprocessingDocument.Open(word, false))
            {
                await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
            }

            var excel = Path.Combine(folder, "a.xlsx");
            using (var document = SpreadsheetDocument.Create(excel, SpreadsheetDocumentType.Workbook))
            {
                document.AddWorkbookPart().Workbook = new(new Sheets());
            }

            using (var document = SpreadsheetDocument.Open(excel, false))
            {
                await Assert.That(document.WorkbookPart!.Workbook!.Sheets).IsNotNull();
            }

            var powerPoint = Path.Combine(folder, "a.pptx");
            using (var document = PresentationDocument.Create(powerPoint, PresentationDocumentType.Presentation))
            {
                document.AddPresentationPart().Presentation = new(new SlideIdList());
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
            document.AddMainDocumentPart().Document = new(new Body());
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
            document.AddWorkbookPart().Workbook = new(new Sheets());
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
            document.AddPresentationPart().Presentation = new(new SlideIdList());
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
            document.AddMainDocumentPart().Document = new();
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
