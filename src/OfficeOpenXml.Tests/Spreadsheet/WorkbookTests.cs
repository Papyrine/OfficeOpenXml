using OfficeOpenXml.Office2016.Excel;
using OfficeOpenXml.Office2019.Excel.CalcFeatures;
using OfficeOpenXml.Office2021.Excel.ExternalLinks;
using OfficeOpenXml.Spreadsheet;

/// <summary>
/// Excel writes an xr:revisionPtr in every workbook, and an xcalcf:calcFeatures in those with functions that need it.
/// An xxlnp:externalLinksPr says whether links to other workbooks are refreshed periodically. The schema files have their
/// types but no parent for them, which <c>SchemaCorrections</c> in the generator corrects. Without that, they were read
/// as unknown elements.
/// </summary>
public class WorkbookTests
{
    [Test]
    public async Task ReadsTheRevisionThatExcelWrites()
    {
        using var stream = GetStream(TestFiles.MixedFilters);
        using var document = SpreadsheetDocument.Open(stream, false);

        var revision = document.WorkbookPart!.Workbook!.Elements<RevisionPtr>().Single();

        await Assert.That(revision.RevIDLastSave!.Value).IsEqualTo(0UL);
        await Assert.That(revision.DocumentId!.Value).IsEqualTo("8_{309F516F-35EE-4B65-B8DF-62235F837700}");

        // Excel also writes attributes that the class has no properties for
        await Assert.That(revision.CloneNode(true).OuterXml).IsEqualTo(revision.OuterXml);
        await Assert.That(revision.OuterXml).Contains("xr6:coauthVersionLast=\"47\"");
    }

    [Test]
    public async Task ReadsTheFeaturesThatExcelWrites()
    {
        using var stream = GetStream(TestFiles.SmartArtExtensions);
        using var document = SpreadsheetDocument.Open(stream, false);

        var extension = document.WorkbookPart!.Workbook!
            .Descendants<WorkbookExtension>()
            .Single(_ => _.Uri == "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}");
        var features = extension.Elements<CalcFeatures>().Single();

        await Assert.That(features.ChildElements).IsNotEmpty();
        await Assert.That(features.ChildElements.Count).IsEqualTo(features.Elements<CalcFeature>().Count());
        await Assert.That(features.Elements<CalcFeature>().Select(_ => _.Name!.Value)).Contains("microsoft.com:RD");
        await Assert.That(features.CloneNode(true).OuterXml).IsEqualTo(features.OuterXml);
    }

    [Test]
    public async Task ReadsTheSettingsForLinksThatExcelWrites()
    {
        using var stream = GetStream(TestFiles.ExternalLinks);
        using var document = SpreadsheetDocument.Open(stream, false);

        var extension = document.WorkbookPart!.Workbook!
            .Descendants<WorkbookExtension>()
            .Single(_ => _.Uri == "{FCE6A71B-6B00-49CD-AB44-F6B1AE7CDE65}");
        var links = extension.Elements<ExternalLinksPr>().Single();

        await Assert.That(links.AutoRefresh!.Value).IsTrue();
        await Assert.That(links.CloneNode(true).OuterXml).IsEqualTo(links.OuterXml);
    }

    /// <summary>
    /// What is added to a workbook that Excel saved has to go to the right side of the revision.
    /// </summary>
    [Test]
    public async Task ElementsAreInOrder()
    {
        using var stream = GetStream(TestFiles.MixedFilters);
        using var document = SpreadsheetDocument.Open(stream, false);

        var workbook = (Workbook) document.WorkbookPart!.Workbook!.CloneNode(true);
        workbook.WorkbookProtection = new()
        {
            LockStructure = true
        };

        var names = workbook.ChildElements.Select(_ => _.LocalName).ToList();
        var index = names.IndexOf("revisionPtr");

        await Assert.That(names[index + 1]).IsEqualTo("workbookProtection");
        await Assert.That(names[index + 2]).IsEqualTo("bookViews");
        await Assert.That(names.IndexOf("workbookPr")).IsLessThan(index);
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(workbook)).IsEmpty();
    }

    [Test]
    public async Task RevisionIsAddedInOrder()
    {
        var workbook = new Workbook(
            new WorkbookProperties(),
            new BookViews(new WorkbookView()),
            new Sheets(
                new Sheet
                {
                    Name = "Sheet1",
                    SheetId = 1,
                    Id = "rId1",
                }));

        workbook.AddChild(
            new RevisionPtr
            {
                RevIDLastSave = 0,
                DocumentId = "8_{309F516F-35EE-4B65-B8DF-62235F837700}",
            });

        await Assert.That(workbook.ChildElements.Select(_ => _.LocalName))
            .IsEquivalentTo(["workbookPr", "revisionPtr", "bookViews", "sheets"], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentsThatExcelSavedAreValid(FileFormatVersions version)
    {
        foreach (var name in new[] {TestFiles.MixedFilters, TestFiles.ExternalLinks})
        {
            using var stream = GetStream(name);
            using var document = SpreadsheetDocument.Open(stream, false);

            var errors = new OpenXmlValidator(version)
                .Validate(document)
                .Select(_ => $"{_.Id} {_.Path?.XPath}");

            await Assert.That(errors).IsEmpty();
        }
    }
}
