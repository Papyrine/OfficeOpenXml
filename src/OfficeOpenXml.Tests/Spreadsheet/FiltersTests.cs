// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Spreadsheet;
using RichData2 = OfficeOpenXml.Office2019.Excel.RichData2;
using X14 = OfficeOpenXml.Office2010.Excel;

/// <summary>
/// CT_Filters is a sequence of filter [0..*] followed by dateGroupItem [0..*] (ISO/IEC 29500-1 18.3.2.8).
/// MS-XLSX allows x14:filter elements in place of the x:filter elements.
/// </summary>
/// <remarks>
/// The schema files have a choice of the three, which <c>SchemaCorrections</c> in the generator corrects.
/// Excel agrees with the sequence: it opens and saves a list with values and then dates, and refuses to open
/// one with a date before a value.
/// </remarks>
public class FiltersTests
{
    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task EmptyIsValid(FileFormatVersions version) =>
        AssertValid(version, new());

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task FiltersOnlyIsValid(FileFormatVersions version) =>
        AssertValid(version, new(CreateFilter("a"), CreateFilter("b")));

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task DateGroupItemsOnlyIsValid(FileFormatVersions version) =>
        AssertValid(version, new(CreateDateGroupItem(2023), CreateDateGroupItem(2024)));

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task FilterFollowedByDateGroupItemIsValid(FileFormatVersions version) =>
        AssertValid(
            version,
            new(
                CreateFilter("a"),
                CreateFilter("b"),
                CreateDateGroupItem(2023),
                CreateDateGroupItem(2024)));

    [Test]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task X14FilterFollowedByDateGroupItemIsValid(FileFormatVersions version) =>
        AssertValid(
            version,
            new(
                new X14.Filter
                {
                    Val = "a"
                },
                new X14.Filter
                {
                    Val = "b"
                },
                CreateDateGroupItem(2024)));

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public Task DateGroupItemFollowedByFilterIsInvalid(FileFormatVersions version) =>
        AssertInvalid(version, new(CreateDateGroupItem(2024), CreateFilter("a")));

    [Test]
    public Task X14FilterIsInvalidInOffice2007() =>
        AssertInvalid(
            FileFormatVersions.Office2007,
            new(
                new X14.Filter
                {
                    Val = "a"
                }));

    [Test]
    public Task X14FilterMixedWithFilterIsInvalid() =>
        AssertInvalid(
            FileFormatVersions.Microsoft365,
            new(
                new X14.Filter
                {
                    Val = "a"
                },
                CreateFilter("b")));

    /// <summary>
    /// The document was saved by Excel, so it shows what Excel writes for a column that is filtered on both.
    /// </summary>
    [Test]
    public async Task ExcelWritesValuesAndDatesInOneList()
    {
        using var stream = GetStream(TestFiles.MixedFilters);
        using var document = SpreadsheetDocument.Open(stream, false);

        var filters = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Filters>().Single();

        await Assert.That(filters.ChildElements.Select(_ => _.GetType()))
            .IsEquivalentTo([typeof(Filter), typeof(DateGroupItem)], CollectionOrdering.Matching);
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
        using var stream = GetStream(TestFiles.MixedFilters);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// The column was filtered with <c>Range.AutoFilter</c>. Excel then writes the same list in an extension, whose element
    /// had no parent in the schema files, and was an unknown one.
    /// </summary>
    [Test]
    public async Task ExcelCanWriteThemInAnExtension()
    {
        using var stream = GetStream(TestFiles.RichFilters);
        using var document = SpreadsheetDocument.Open(stream, false);
        var worksheet = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

        await Assert.That(worksheet.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var column = worksheet.Descendants<FilterColumn>().Single();
        await Assert.That(column.Filters).IsNull();

        var filters = column.GetFirstChild<ExtensionList>()!.GetFirstChild<Extension>()!.GetFirstChild<RichData2.RichFilterColumn>()!.RichFilters!;
        await Assert.That(filters.Elements<RichData2.RichFilter>().Select(_ => _.Val!.Value!)).IsEquivalentTo(["7", "apple"], CollectionOrdering.Matching);
        await Assert.That(filters.Elements<RichData2.RichDateGroupItem>().Single().Year!.Value).IsEqualTo((ushort) 2020);
    }

    /// <summary>
    /// Excel reads this one and writes it again.
    /// </summary>
    [Test]
    public async Task SortStateCanHaveARichCondition()
    {
        var sort = new SortState(
            """
            <sortState ref="A2:A7" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <extLst>
                <ext uri="{0FC57C36-975A-43D2-8416-536B9B585D1B}" xmlns:xlrd2="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2">
                  <xlrd2:richSortCondition ref="A2:A7" richSortKey="Price"/>
                </ext>
              </extLst>
            </sortState>
            """);

        await Assert.That(sort.Descendants<RichData2.RichSortCondition>().Single().Reference!.Value).IsEqualTo("A2:A7");
    }

    /// <summary>
    /// Any element is still allowed in an extension, for every version.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task ExtensionIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.RichFilters);
        using var document = SpreadsheetDocument.Open(stream, false);

        await Assert.That(new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}")).IsEmpty();

        var extension = new Extension("<ext uri=\"a\" xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><other xmlns=\"http://sample.org\"/></ext>");
        await Assert.That(extension.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(new OpenXmlValidator(version).Validate(extension)).IsEmpty();
    }

    static Filter CreateFilter(string value) =>
        new()
        {
            Val = value
        };

    static DateGroupItem CreateDateGroupItem(ushort year) =>
        new()
        {
            Year = year,
            DateTimeGrouping = DateTimeGroupingValues.Year,
        };

    static async Task AssertValid(FileFormatVersions version, Filters filters) =>
        await Assert.That(new OpenXmlValidator(version).Validate(filters)).IsEmpty();

    static async Task AssertInvalid(FileFormatVersions version, Filters filters) =>
        await Assert.That(new OpenXmlValidator(version).Validate(filters)).IsNotEmpty();
}
