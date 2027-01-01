using OfficeOpenXml.CustomProperties;
using OfficeOpenXml.VariantTypes;
using OfficeOpenXml.Wordprocessing;

namespace Snippets;

/// <summary>
/// The code in docs/HowToPackages.md. MarkdownSnippets copies each region into it when this project builds.
/// It is based on Microsoft's samples, from https://github.com/OfficeDev/open-xml-docs under the MIT license.
/// </summary>
public class PackageGuide
{
    #region PackageEditStream

    static void AddParagraph(Stream stream, string text)
    {
        using var document = WordprocessingDocument.Open(stream, isEditable: true);
        var body = document.MainDocumentPart!.Document!.Body!;

        // The properties of the last section have to stay at the end of the body
        body.InsertBefore(
            new Paragraph(new Run(new Text(text))),
            body.GetFirstChild<SectionProperties>());
    }

    #endregion

    [Test]
    public async Task EditStream()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);

        AddParagraph(stream, "Added");

        using var document = WordprocessingDocument.Open(stream, isEditable: false);
        await Assert.That(document.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Last().InnerText).IsEqualTo("Added");
        await GuideAssert.IsValid(document);
    }

    [Test]
    public async Task ManualSave()
    {
        using var file = new TempFile(".docx");
        using (var document = WordprocessingDocument.Create(file, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new(new Body(new Paragraph()));
        }

        Edit(file, isConfirmed: false);
        await Assert.That(ReadText(file)).IsEmpty();

        Edit(file, isConfirmed: true);
        await Assert.That(ReadText(file)).IsEqualTo("Changed");

        static void Edit(string path, bool isConfirmed)
        {
            #region PackageManualSave

            var settings = new OpenSettings
            {
                AutoSave = false
            };
            using var document = WordprocessingDocument.Open(path, isEditable: true, settings);

            var paragraph = document.MainDocumentPart!.Document!.Body!.GetFirstChild<Paragraph>()!;
            paragraph.AppendChild(new Run(new Text("Changed")));

            // Without this, closing the document drops the change
            if (isConfirmed)
            {
                document.Save();
            }

            #endregion
        }

        static string ReadText(string path)
        {
            using var document = WordprocessingDocument.Open(path, isEditable: false);
            return document.MainDocumentPart!.Document!.InnerText;
        }
    }

    [Test]
    public async Task Copy()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx);
        using var template = WordprocessingDocument.Open(stream, isEditable: false);
        using var target = new MemoryStream();

        #region PackageCopy

        using (var copy = template.Clone(target, isEditable: true))
        {
            copy.PackageProperties.Title = "The copy";
        }

        #endregion

        using var result = WordprocessingDocument.Open(target, isEditable: false);
        await Assert.That(result.PackageProperties.Title).IsEqualTo("The copy");
        await Assert.That(template.PackageProperties.Title).IsNotEqualTo("The copy");
    }

    [Test]
    public async Task ListParts()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx);
        using var document = WordprocessingDocument.Open(stream, isEditable: false);

        #region PackageListParts

        foreach (var part in document.GetAllParts())
        {
            Console.WriteLine($"{part.Uri} {part.ContentType}");
        }

        #endregion

        await Assert.That(TestContext.Current!.GetStandardOutput()).Contains("/word/document.xml application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
    }

    #region PackageReadPart

    static string ReadXml(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    #endregion

    [Test]
    public async Task ReadPart()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx);
        using var document = WordprocessingDocument.Open(stream, isEditable: false);

        await Assert.That(ReadXml(document.MainDocumentPart!)).Contains("<w:body>");
    }

    #region PackageAddPart

    static string AddCustomXml(MainDocumentPart mainPart, Stream xml)
    {
        var part = mainPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);
        part.FeedData(xml);

        // The id of the relationship, which is how the main part finds the new one
        return mainPart.GetIdOfPart(part);
    }

    #endregion

    [Test]
    public async Task AddPart()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);
        using var document = WordprocessingDocument.Open(stream, isEditable: true);
        var mainPart = document.MainDocumentPart!;

        using var xml = new MemoryStream("<invoice number='17' />"u8.ToArray());
        var id = AddCustomXml(mainPart, xml);

        await Assert.That(ReadXml(mainPart.GetPartById(id))).IsEqualTo("<invoice number='17' />");
        await GuideAssert.IsValid(document);
    }

    #region PackageCopyPart

    static void CopyTheme(WordprocessingDocument source, WordprocessingDocument target)
    {
        var targetPart = target.MainDocumentPart!;
        if (targetPart.ThemePart is { } oldTheme)
        {
            targetPart.DeletePart(oldTheme);
        }

        // This also copies the parts that the theme refers to, such as its images
        targetPart.AddPart(source.MainDocumentPart!.ThemePart!);
    }

    #endregion

    [Test]
    public async Task CopyPart()
    {
        using var sourceStream = GetStream(TestFiles.Document);
        using var source = WordprocessingDocument.Open(sourceStream, isEditable: false);
        using var targetStream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);
        using var target = WordprocessingDocument.Open(targetStream, isEditable: true);

        CopyTheme(source, target);

        await Assert.That(ReadXml(target.MainDocumentPart!.ThemePart!)).IsEqualTo(ReadXml(source.MainDocumentPart!.ThemePart!));
        await GuideAssert.IsValid(target);
    }

    [Test]
    public async Task RemovePart()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);
        using var document = WordprocessingDocument.Open(stream, isEditable: true);
        var mainPart = document.MainDocumentPart!;
        await Assert.That(mainPart.ThemePart).IsNotNull();

        #region PackageRemovePart

        if (mainPart.ThemePart is { } themePart)
        {
            mainPart.DeletePart(themePart);
        }

        #endregion

        await Assert.That(mainPart.ThemePart).IsNull();
        await GuideAssert.IsValid(document);
    }

    [Test]
    public async Task Properties()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);
        using var document = WordprocessingDocument.Open(stream, isEditable: true);

        #region PackageProperties

        // Title, author, keywords and so on
        document.PackageProperties.Title = "Annual report";
        document.PackageProperties.Creator = "Jose Contoso";

        // What the application adds, such as the company and the number of pages
        var part = document.ExtendedFilePropertiesPart ?? document.AddExtendedFilePropertiesPart();
        part.Properties ??= new();
        part.Properties.Company = new("Contoso");

        #endregion

        using var copyStream = new MemoryStream();
        using var copy = document.Clone(copyStream);
        await Assert.That(copy.PackageProperties.Title).IsEqualTo("Annual report");
        await Assert.That(copy.ExtendedFilePropertiesPart!.Properties!.Company!.Text).IsEqualTo("Contoso");
        await GuideAssert.IsValid(document);
    }

    #region PackageCustomProperty

    static void SetCustomProperty(WordprocessingDocument document, string name, OpenXmlElement value)
    {
        var part = document.CustomFilePropertiesPart ?? document.AddCustomFilePropertiesPart();
        part.Properties ??= new();

        var existing = part.Properties
            .Elements<CustomDocumentProperty>()
            .FirstOrDefault(_ => string.Equals(_.Name?.Value, name, StringComparison.OrdinalIgnoreCase));
        existing?.Remove();

        // The ids start at 2
        var lastId = part.Properties
            .Elements<CustomDocumentProperty>()
            .Select(_ => _.PropertyId!.Value)
            .DefaultIfEmpty(1)
            .Max();
        part.Properties.AppendChild(
            new CustomDocumentProperty(value)
            {
                // Every custom property has this format id
                FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                PropertyId = lastId + 1,
                Name = name
            });
    }

    #endregion

    [Test]
    public async Task CustomProperties()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx, isEditable: true);
        using var document = WordprocessingDocument.Open(stream, isEditable: true);

        #region PackageCustomPropertyUsage

        SetCustomProperty(document, "Client", new VTLPWSTR("Contoso"));
        SetCustomProperty(document, "Version", new VTInt32("3"));
        SetCustomProperty(document, "Approved", new VTBool("true"));
        SetCustomProperty(document, "Reviewed", new VTFileTime("2027-01-31T00:00:00Z"));

        #endregion

        SetCustomProperty(document, "client", new VTLPWSTR("Fabrikam"));

        var properties = document.CustomFilePropertiesPart!.Properties!
            .Elements<CustomDocumentProperty>()
            .Select(_ => $"{_.PropertyId} {_.Name}={_.InnerText}");
        await Assert.That(properties).IsEquivalentTo(
            ["3 Version=3", "4 Approved=true", "5 Reviewed=2027-01-31T00:00:00Z", "6 client=Fabrikam"],
            CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    [Test]
    public async Task MarkupCompatibility()
    {
        using var file = OpenFile(TestFiles.Mcdoc, FileAccess.Read);
        var path = file.Path;

        #region PackageMarkupCompatibility

        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(
                MarkupCompatibilityProcessMode.ProcessAllParts,
                FileFormatVersions.Office2013)
        };
        using var document = WordprocessingDocument.Open(path, isEditable: false, settings);

        #endregion

        await Assert.That(document.MainDocumentPart!.Document!.Descendants<AlternateContent>()).IsEmpty();
        using var unprocessed = WordprocessingDocument.Open(path, isEditable: false);
        await Assert.That(unprocessed.MainDocumentPart!.Document!.Descendants<AlternateContent>()).IsNotEmpty();
    }
}
