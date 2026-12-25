// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Validation;
using static OfficeOpenXml.Tests.TestAssets;
using X14 = OfficeOpenXml.Office2010.Excel;

namespace OfficeOpenXml.Tests;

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
    public async Task EmptyIsValid(FileFormatVersions version) =>
        await AssertValid(version, new());

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task FiltersOnlyIsValid(FileFormatVersions version) =>
        await AssertValid(version, new(CreateFilter("a"), CreateFilter("b")));

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DateGroupItemsOnlyIsValid(FileFormatVersions version) =>
        await AssertValid(version, new(CreateDateGroupItem(2023), CreateDateGroupItem(2024)));

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task FilterFollowedByDateGroupItemIsValid(FileFormatVersions version) =>
        await AssertValid(
            version,
            new(
                CreateFilter("a"),
                CreateFilter("b"),
                CreateDateGroupItem(2023),
                CreateDateGroupItem(2024)));

    [Test]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task X14FilterFollowedByDateGroupItemIsValid(FileFormatVersions version) =>
        await AssertValid(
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
    public async Task DateGroupItemFollowedByFilterIsInvalid(FileFormatVersions version) =>
        await AssertInvalid(version, new(CreateDateGroupItem(2024), CreateFilter("a")));

    [Test]
    public async Task X14FilterIsInvalidInOffice2007() =>
        await AssertInvalid(
            FileFormatVersions.Office2007,
            new(
                new X14.Filter
                {
                    Val = "a"
                }));

    [Test]
    public async Task X14FilterMixedWithFilterIsInvalid() =>
        await AssertInvalid(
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

        var filters = document.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<Filters>().Single();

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
