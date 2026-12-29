using OfficeOpenXml.Office.SpreadSheetML.Y2023.ShowDataTypeIcons;
using OfficeOpenXml.Spreadsheet;

/// <summary>
/// Whether Excel shows the icons of data types such as stocks. The schema files don't have the namespace, so the setting was
/// an unknown element.
/// </summary>
public class DataTypeIconTests
{
    const string uri = "{77bfe23e-c014-4d31-8a63-9c772dbf06b6}";

    /// <summary>
    /// The document was saved by Excel.
    /// </summary>
    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.DataTypeIcons);
        using var document = SpreadsheetDocument.Open(stream, false);
        var worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

        await Assert.That(worksheet.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var icons = worksheet.Descendants<SheetView>().Single().Descendants<ShowDataTypeIcons>().Single();

        await Assert.That(icons.Visible!.Value).IsFalse();
        await Assert.That(((Extension)icons.Parent!).Uri!.Value).IsEqualTo(uri);

        // Without the element, the icons are shown
        var views = worksheet.Descendants<CustomSheetView>().Select(_ => $"{_.Descendants<ShowDataTypeIconsCustomSheetView>().SingleOrDefault()?.Visible}");

        await Assert.That(views).IsEquivalentTo(["0", ""], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatExcelSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.DataTypeIcons);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    public async Task RoundTrips()
    {
        var view = new SheetView(
            new ExtensionList(
                new Extension(
                    new ShowDataTypeIcons
                    {
                        Visible = false
                    })
                {
                    Uri = uri
                }))
        {
            WorkbookViewId = 0
        };

        await Assert.That(view.OuterXml).Contains("<xlsdti:showDataTypeIcons visible=\"0\" xmlns:xlsdti=\"http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons\" />");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(view)).IsEmpty();
        await Assert.That(new SheetView(view.OuterXml).Descendants<ShowDataTypeIcons>().Single().Visible!.Value).IsFalse();
    }
}
