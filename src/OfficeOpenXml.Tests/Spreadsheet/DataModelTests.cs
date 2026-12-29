using OfficeOpenXml.Office2013.Drawing.Chart;
using OfficeOpenXml.Office2013.Excel;
using OfficeOpenXml.Office2016.ExcelAc;
using OfficeOpenXml.Spreadsheet;
using CatAxExtension = OfficeOpenXml.Drawing.Charts.CatAxExtension;
using ChartSpaceExtension = OfficeOpenXml.Drawing.Charts.ChartSpaceExtension;
using Extension = OfficeOpenXml.Spreadsheet.Extension;
using NumberingFormat = OfficeOpenXml.Office2013.Drawing.Chart.NumberingFormat;

/// <summary>
/// What Excel writes for a data model. The schema files don't say where some of its elements are, and have the source and
/// the number formats of a pivot chart with names that Excel ignores. Validation reported a workbook that Excel had saved.
/// </summary>
public class DataModelTests
{
    /// <summary>
    /// Excel saved the document, with a pivot table whose dates are grouped, and a chart that has no pivot table on a worksheet.
    /// </summary>
    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.DataModel);
        using var document = SpreadsheetDocument.Open(stream, false);

        var unknown = document.GetAllParts()
            .Select(_ => _.RootElement)
            .OfType<OpenXmlElement>()
            .SelectMany(_ => _.Descendants<OpenXmlUnknownElement>())
            .Select(_ => _.LocalName);

        // The schema files have a class for these, but in the wrong parent
        await Assert.That(unknown).IsEquivalentTo(["pivotOptions16", "showExpandCollapseFieldButtons"]);

        var workbook = document.WorkbookPart!.Workbook!;
        var groupings = workbook.Descendants<ModelTimeGroupings>().Single();

        await Assert.That(((Extension)groupings.Parent!).Uri!.Value).IsEqualTo("{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}");
        await Assert.That(groupings.Descendants<CalculatedTimeColumn>().Select(_ => _.ColumnName!.Value!))
            .IsEquivalentTo(["Day (Year)", "Day (Quarter)", "Day (Month Index)", "Day (Month)"], CollectionOrdering.Matching);
    }

    /// <summary>
    /// The pivot table of the chart is in the workbook, and the other one in its worksheet.
    /// </summary>
    [Test]
    public async Task WorkbooksHavePivotTables()
    {
        using var stream = GetStream(TestFiles.DataModel);
        using var document = SpreadsheetDocument.Open(stream, false);
        var workbook = document.WorkbookPart!;
        var ofChart = workbook.PivotTableParts.Single();

        await Assert.That(workbook.GetIdOfPart(ofChart)).IsEqualTo(workbook.Workbook!.Descendants<PivotTableReference>().Single().Id!.Value);
        await Assert.That(ofChart.PivotTableDefinition!.Name!.Value).IsEqualTo("PivotChartTable1");
        await Assert.That(workbook.WorksheetParts.SelectMany(_ => _.PivotTableParts).Single().PivotTableDefinition!.Name!.Value).IsEqualTo("Grouped");

        var formats = ofChart.PivotTableDefinition.Descendants<PivotTableServerFormats>().Single();

        await Assert.That(((PivotTableDefinitionExtension)formats.Parent!).Uri!.Value).IsEqualTo("{C510F80B-63DE-4267-81D5-13C33094786E}");
        await Assert.That(formats.Elements<OfficeOpenXml.Office2013.Excel.ServerFormat>().Single().Format!.Value).IsEqualTo(@"\$#,0.00;-\$#,0.00;\$#,0.00");
    }

    [Test]
    public async Task ReadsThePivotChart()
    {
        using var stream = GetStream(TestFiles.DataModel);
        using var document = SpreadsheetDocument.Open(stream, false);
        var chart = document.WorkbookPart!.WorksheetParts
            .Select(_ => _.DrawingsPart)
            .OfType<DrawingsPart>()
            .SelectMany(_ => _.ChartParts)
            .Single()
            .ChartSpace!;

        var source = chart.Descendants<PivotSource>().Single();

        await Assert.That(source.PivotTableName!.Text).IsEqualTo("[DataModel.xlsx]PivotChartTable1");
        await Assert.That(source.FormatId!.Val!.Value).IsEqualTo(0u);

        var options = (PivotOptions)source.NextSibling()!;

        await Assert.That(options.DropZoneFilter!.Val!.Value).IsTrue();
        await Assert.That(options.DropZoneCategories!.Val!.Value).IsTrue();
        await Assert.That(options.DropZoneData!.Val!.Value).IsTrue();
        await Assert.That(options.DropZoneSeries!.Val!.Value).IsTrue();
        await Assert.That(options.DropZonesVisible!.Val!.Value).IsTrue();

        var formats = chart.Descendants<NumberingFormat>().ToList();

        await Assert.That(formats.Select(_ => _.FormatCode!.Value!))
            .IsEquivalentTo(["General", @"\$#,##0.00;\-\$#,##0.00;\$#,##0.00"], CollectionOrdering.Matching);
        await Assert.That(formats.All(_ => _.SourceLinked!.Value)).IsTrue();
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
        using var stream = GetStream(TestFiles.DataModel);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath} {_.Description}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// Excel 16.0 ignores the source when its children are in the namespace of the other charts, and the format when an
    /// attribute has no prefix.
    /// </summary>
    [Test]
    public async Task WritesTheNamesThatExcelReads()
    {
        var extension = new ChartSpaceExtension(
            new PivotSource
            {
                PivotTableName = new("Name"),
                FormatId = new()
                {
                    Val = 3
                },
            },
            new PivotOptions
            {
                DropZonesVisible = new()
                {
                    Val = true
                },
            })
        {
            Uri = "{723BEF56-08C2-4564-9609-F4CBC75E7E54}"
        };

        await Assert.That(extension.InnerXml).IsEqualTo(
            """<c15:pivotSource xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:name>Name</c15:name><c15:fmtId val="3" /></c15:pivotSource><c15:pivotOptions xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:dropZonesVisible val="1" /></c15:pivotOptions>""");
        await Assert.That(Validate(extension)).IsEmpty();

        var format = new NumberingFormat
        {
            FormatCode = "0.0",
            SourceLinked = true,
        };
        var attributes = format.GetAttributes().Select(_ => $"{_.Prefix}:{_.LocalName} {_.NamespaceUri} {_.Value}");

        await Assert.That(attributes).IsEquivalentTo(
            [
                "c:formatCode http://schemas.openxmlformats.org/drawingml/2006/chart 0.0",
                "c:sourceLinked http://schemas.openxmlformats.org/drawingml/2006/chart 1",
            ],
            CollectionOrdering.Matching);

        var axis = new CatAxExtension(format)
        {
            Uri = "{F40574EE-89B7-4290-83BB-5DA773EAF853}"
        };

        await Assert.That(new CatAxExtension(axis.OuterXml).GetFirstChild<NumberingFormat>()!.FormatCode!.Value).IsEqualTo("0.0");
        await Assert.That(Validate(axis)).IsEmpty();
    }

    /// <summary>
    /// The source can have the options after it, once. Options without a source count as any element, so they aren't reported.
    /// </summary>
    [Test]
    public async Task TheSourceCanHaveOptions()
    {
        var source = new PivotSource(new PivotTableName("Name"), new FormatId { Val = 0 });
        var withSource = new ChartSpaceExtension(source) { Uri = "uri" };
        var twice = new ChartSpaceExtension(source.CloneNode(true), new PivotOptions(), new PivotOptions()) { Uri = "uri" };

        var withoutSource = new ChartSpaceExtension(new PivotOptions()) { Uri = "uri" };

        await Assert.That(Validate(withSource)).IsEmpty();
        await Assert.That(Validate(withoutSource)).IsEmpty();
        await Assert.That(Validate(twice)).IsEquivalentTo(["Sch_UnexpectedElementContentExpectingComplex"]);
        await Assert.That(Validate(new PivotSource(new PivotTableName("Name")))).IsEquivalentTo(["Sch_IncompleteContentExpectingComplex"]);
    }

    /// <summary>
    /// 1 to 8 are in the standard, and 100 to 103 are for the sources of a data model.
    /// </summary>
    [Test]
    [Arguments(0u, false)]
    [Arguments(1u, true)]
    [Arguments(8u, true)]
    [Arguments(9u, false)]
    [Arguments(99u, false)]
    [Arguments(100u, true)]
    [Arguments(101u, true)]
    [Arguments(102u, true)]
    [Arguments(103u, true)]
    [Arguments(104u, false)]
    public async Task ConnectionsHaveTheTypesOfADataModel(uint type, bool valid)
    {
        using var stream = new MemoryStream();
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        workbook.Workbook = new(new Sheets());
        workbook.AddNewPart<ConnectionsPart>().Connections = new(
            new OfficeOpenXml.Spreadsheet.Connection
            {
                Id = 1,
                Name = "Name",
                Type = type,
                RefreshedVersion = 8,
            });

        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(workbook.ConnectionsPart!)
            .Select(_ => _.Id!);

        await Assert.That(errors).IsEquivalentTo(valid ? Array.Empty<string>() : ["Sem_AttributeValueDataTypeDetailed"]);
    }

    [Test]
    public async Task PivotTablesCanBeAddedToAWorkbook()
    {
        using var stream = new MemoryStream();

        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new(new Sheets());
            workbook.AddNewPart<PivotTablePart>().PivotTableDefinition = new() { Name = "First" };
            workbook.AddNewPart<PivotTablePart>().PivotTableDefinition = new() { Name = "Second" };
        }

        using var opened = SpreadsheetDocument.Open(stream, false);

        await Assert.That(opened.WorkbookPart!.PivotTableParts.Select(_ => _.PivotTableDefinition!.Name!.Value!)).IsEquivalentTo(["First", "Second"]);
    }

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
