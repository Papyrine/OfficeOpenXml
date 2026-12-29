using OfficeOpenXml.Office.SpreadSheetML.Y2026.PivotDataSourceClean;
using OfficeOpenXml.Office2019.Excel.PivotDefaultLayout;
using OfficeOpenXml.Spreadsheet;

/// <summary>
/// Excel 16.0 writes whether a pivot cache had the current data of its source. The schema files don't have the namespace, so
/// every pivot table had an unknown element.
/// </summary>
public class PivotCacheTests
{
    const string uri = "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}";

    /// <summary>
    /// The document was saved by Excel.
    /// </summary>
    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.PivotTable);
        using var document = SpreadsheetDocument.Open(stream, false);
        var cache = document.WorkbookPart!.PivotTableCacheDefinitionParts.Single().PivotCacheDefinition!;

        await Assert.That(cache.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var clean = cache.Descendants<DataSourceClean>().Single();

        await Assert.That(clean.Text).IsEqualTo("1");
        await Assert.That(((PivotCacheDefinitionExtension)clean.Parent!).Uri!.Value).IsEqualTo(uri);
    }

    /// <summary>
    /// Excel 16.0 writes this for every pivot table. The schema files have the element, but not that it can be there.
    /// </summary>
    [Test]
    public async Task ReadsTheDefaultsOfAPivotTable()
    {
        using var stream = GetStream(TestFiles.PivotTable);
        using var document = SpreadsheetDocument.Open(stream, false);
        var table = document.WorkbookPart!.WorksheetParts.SelectMany(_ => _.PivotTableParts).Single().PivotTableDefinition!;

        await Assert.That(table.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var defaults = table.Descendants<PivotTableDefinition16>().Single();

        await Assert.That(((PivotTableDefinitionExtension)defaults.Parent!).Uri!.Value).IsEqualTo("{747A6164-185A-40DC-8AA5-F01512510D54}");
        await Assert.That(defaults.EnabledSubtotalsDefault).IsNull();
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
        using var stream = GetStream(TestFiles.PivotTable);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    [Arguments("1", new string[0])]
    [Arguments("true", new string[0])]
    [Arguments("yes", new[] {"Sch_ElementValueDataTypeDetailed"})]
    public async Task RoundTrips(string value, string[] expected)
    {
        var list = new PivotCacheDefinitionExtensionList(
            new PivotCacheDefinitionExtension(new DataSourceClean(value))
            {
                Uri = uri
            });

        await Assert.That(list.OuterXml).Contains($"<xlpdsc:dataSourceClean xmlns:xlpdsc=\"http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean\">{value}</xlpdsc:dataSourceClean>");
        await Assert.That(new PivotCacheDefinitionExtensionList(list.OuterXml).Descendants<DataSourceClean>().Single().Text).IsEqualTo(value);
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(list).Select(_ => _.Id!)).IsEquivalentTo(expected);
    }
}
