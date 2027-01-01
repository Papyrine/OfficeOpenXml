#region ExcelUsings

using OfficeOpenXml.Spreadsheet;
using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;
using XDR = OfficeOpenXml.Drawing.Spreadsheet;

#endregion

namespace Snippets;

/// <summary>
/// The code in docs/HowToExcel.md. MarkdownSnippets copies each region into it when this project builds.
/// It is based on Microsoft's samples, from https://github.com/OfficeDev/open-xml-docs under the MIT license.
/// </summary>
public class ExcelGuide
{
    #region ExcelCreate

    static void CreateWorkbook(Stream stream)
    {
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
        var workbookPart = document.AddWorkbookPart();
        workbookPart.Workbook = new();

        // Excel doesn't open a workbook without a worksheet
        AddWorksheet(workbookPart, "Sales");
    }

    #endregion

    #region ExcelAddWorksheet

    static WorksheetPart AddWorksheet(WorkbookPart workbookPart, string name)
    {
        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new(new SheetData());

        // The list of sheets has the names and the order of the tabs
        var workbook = workbookPart.Workbook!;
        workbook.Sheets ??= new();
        var lastId = workbook.Sheets
            .Elements<Sheet>()
            .Select(_ => _.SheetId!.Value)
            .DefaultIfEmpty(0u)
            .Max();
        workbook.Sheets.AppendChild(
            new Sheet
            {
                Name = name,
                SheetId = lastId + 1,
                Id = workbookPart.GetIdOfPart(worksheetPart)
            });

        return worksheetPart;
    }

    #endregion

    #region ExcelGetWorksheet

    static WorksheetPart GetWorksheetPart(WorkbookPart workbookPart, string name)
    {
        var sheet = workbookPart.Workbook!.Sheets!
            .Elements<Sheet>()
            .Single(_ => string.Equals(_.Name?.Value, name, StringComparison.OrdinalIgnoreCase));
        return (WorksheetPart) workbookPart.GetPartById(sheet.Id!.Value!);
    }

    #endregion

    [Test]
    public async Task Create()
    {
        using var stream = new MemoryStream();
        CreateWorkbook(stream);

        using var document = SpreadsheetDocument.Open(stream, isEditable: true);
        var workbookPart = document.WorkbookPart!;
        var added = AddWorksheet(workbookPart, "Costs");

        await Assert.That(GetWorksheetPart(workbookPart, "costs")).IsSameReferenceAs(added);
        await Assert.That(workbookPart.Workbook!.Sheets!.Elements<Sheet>().Select(_ => $"{_.SheetId} {_.Name}")).IsEquivalentTo(["1 Sales", "2 Costs"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region ExcelGetCell

    static Cell GetOrAddCell(WorksheetPart worksheetPart, string column, uint rowIndex)
    {
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>()!;

        // Rows and cells have to be in order, and only the ones with something in them are in the file
        var row = sheetData.Elements<Row>().FirstOrDefault(_ => _.RowIndex!.Value >= rowIndex);
        if (row?.RowIndex?.Value != rowIndex)
        {
            row = sheetData.InsertBefore(
                new Row
                {
                    RowIndex = rowIndex
                },
                row);
        }

        var number = ColumnNumber(column);
        var cell = row.Elements<Cell>().FirstOrDefault(_ => ColumnNumber(_.CellReference!.Value!) >= number);
        if (cell is null ||
            ColumnNumber(cell.CellReference!.Value!) != number)
        {
            cell = row.InsertBefore(
                new Cell
                {
                    CellReference = $"{column}{rowIndex}"
                },
                cell);
        }

        return cell;
    }

    // A is 1, Z is 26 and AA is 27. Comparing the text would put AA before B
    static int ColumnNumber(string reference)
    {
        var number = 0;
        foreach (var letter in reference.TakeWhile(char.IsLetter))
        {
            number = number * 26 + letter - 'A' + 1;
        }

        return number;
    }

    #endregion

    [Test]
    public async Task CellsAreInOrder()
    {
        using var document = CreateDocument(out var worksheetPart);

        GetOrAddCell(worksheetPart, "B", 2);
        GetOrAddCell(worksheetPart, "AA", 2);
        GetOrAddCell(worksheetPart, "C", 2);
        GetOrAddCell(worksheetPart, "A", 10);
        GetOrAddCell(worksheetPart, "A", 1);
        var cell = GetOrAddCell(worksheetPart, "AA", 2);

        await Assert.That(GetOrAddCell(worksheetPart, "AA", 2)).IsSameReferenceAs(cell);
        await Assert.That(worksheetPart.Worksheet!.Descendants<Cell>().Select(_ => _.CellReference!.Value!)).IsEquivalentTo(
            ["A1", "B2", "C2", "AA2", "A10"],
            CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    static void WriteValues(WorkbookPart workbookPart, WorksheetPart worksheetPart)
    {
        #region ExcelWriteCells

        var text = GetOrAddCell(worksheetPart, "A", 1);
        text.DataType = CellValues.InlineString;
        text.InlineString = new(new Text("Hawaii"));

        // A cell without a type is a number
        var number = GetOrAddCell(worksheetPart, "B", 1);
        number.CellValue = new(1234.5);

        var boolean = GetOrAddCell(worksheetPart, "C", 1);
        boolean.DataType = CellValues.Boolean;
        boolean.CellValue = new("1");

        // A date is a number too, and only its format says that it is one
        var date = GetOrAddCell(worksheetPart, "D", 1);
        date.CellValue = new(new DateTime(2027, 1, 31).ToOADate());
        date.StyleIndex = AddDateFormat(workbookPart);

        #endregion
    }

    #region ExcelDateFormat

    static uint AddDateFormat(WorkbookPart workbookPart)
    {
        var part = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();

        // Excel expects at least these. The first two fills are always the same
        part.Stylesheet ??= new(
            new Fonts(new Font()),
            new Fills(
                new Fill(
                    new PatternFill
                    {
                        PatternType = PatternValues.None
                    }),
                new Fill(
                    new PatternFill
                    {
                        PatternType = PatternValues.Gray125
                    })),
            new Borders(new Border()),
            new CellStyleFormats(new CellFormat()),
            new CellFormats(new CellFormat()));

        var formats = part.Stylesheet.CellFormats!;
        formats.AppendChild(
            new CellFormat
            {
                // The short date of the user's culture. The formats up to 163 are built in
                NumberFormatId = 14,
                ApplyNumberFormat = true
            });
        formats.Count = (uint) formats.ChildElements.Count;

        // A cell refers to its format by position
        return formats.Count.Value - 1;
    }

    #endregion

    #region ExcelReadCells

    static List<string> ReadSharedStrings(WorkbookPart workbookPart) =>
        workbookPart.SharedStringTablePart?.SharedStringTable?
            .Elements<SharedStringItem>()
            .Select(ReadText)
            .ToList() ?? [];

    // Text with one format is in Text, and text with several is in runs
    static string ReadText(RstType text) =>
        text.GetFirstChild<Text>()?.Text ??
        string.Concat(text.Elements<Run>().Select(_ => _.Text?.Text));

    static string ReadCell(Cell cell, List<string> sharedStrings)
    {
        if (cell.InlineString is { } inline)
        {
            return ReadText(inline);
        }

        var value = cell.CellValue?.Text ?? "";
        if (cell.DataType?.Value == CellValues.SharedString)
        {
            return sharedStrings[int.Parse(value, CultureInfo.InvariantCulture)];
        }

        // A number, a date as a number, 0 or 1 for a boolean, or the last result of a formula
        return value;
    }

    #endregion

    static void WriteCells(WorkbookPart workbookPart, WorksheetPart worksheetPart)
    {
        #region ExcelReadCellsUsage

        var sharedStrings = ReadSharedStrings(workbookPart);
        foreach (var cell in worksheetPart.Worksheet!.Descendants<Cell>())
        {
            Console.WriteLine($"{cell.CellReference}: {ReadCell(cell, sharedStrings)}");
        }

        #endregion
    }

    [Test]
    public async Task WriteAndRead()
    {
        using var document = CreateDocument(out var worksheetPart);
        var workbookPart = document.WorkbookPart!;
        WriteValues(workbookPart, worksheetPart);

        // Excel writes text as shared strings, and text with several formats as runs
        workbookPart.AddNewPart<SharedStringTablePart>().SharedStringTable = new(
            new SharedStringItem(new Text("Plain")),
            new SharedStringItem(new Run(new Text("Ri")), new Run(new Text("ch")), new PhoneticRun(new Text("reading")) { BaseTextStartIndex = 0, EndingBaseIndex = 1 }));
        var shared = GetOrAddCell(worksheetPart, "E", 1);
        shared.DataType = CellValues.SharedString;
        shared.CellValue = new(1);

        await Assert.That(ReadSharedStrings(workbookPart)).IsEquivalentTo(["Plain", "Rich"], CollectionOrdering.Matching);

        WriteCells(workbookPart, worksheetPart);
        var lines = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(lines).IsEquivalentTo(["A1: Hawaii", "B1: 1234.5", "C1: 1", "D1: 46418", "E1: Rich"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region ExcelReadRows

    static IEnumerable<Row> ReadRows(WorksheetPart worksheetPart)
    {
        using var reader = OpenXmlReader.Create(worksheetPart);
        while (reader.Read())
        {
            if (reader.ElementType != typeof(Row))
            {
                continue;
            }

            // Only one row is in memory at a time
            do
            {
                yield return (Row) reader.LoadCurrentElement()!;
            } while (reader.ReadNextSibling());
        }
    }

    #endregion

    [Test]
    public async Task ReadLargeWorksheet()
    {
        using var document = CreateDocument(out var worksheetPart);
        for (var i = 1u; i <= 100; i++)
        {
            GetOrAddCell(worksheetPart, "A", i).CellValue = new((int) i);
        }

        document.Save();

        var sum = ReadRows(worksheetPart).Sum(_ => double.Parse(_.GetFirstChild<Cell>()!.CellValue!.Text, CultureInfo.InvariantCulture));
        await Assert.That(sum).IsEqualTo(5050);
    }

    #region ExcelFormula

    static void SetFormula(WorkbookPart workbookPart, Cell cell, string formula)
    {
        cell.CellFormula = new(formula);

        // The old result would be wrong now
        cell.DataType = null;
        cell.CellValue = null;

        // Calculates the workbook when Excel opens it
        var workbook = workbookPart.Workbook!;
        workbook.CalculationProperties ??= new();
        workbook.CalculationProperties.FullCalculationOnLoad = true;
    }

    #endregion

    #region ExcelDeleteCalculationChain

    static void DeleteCalculationChain(WorkbookPart workbookPart)
    {
        if (workbookPart.CalculationChainPart is { } chain)
        {
            workbookPart.DeletePart(chain);
        }
    }

    #endregion

    [Test]
    public async Task Formulas()
    {
        using var document = CreateDocument(out var worksheetPart);
        var workbookPart = document.WorkbookPart!;
        GetOrAddCell(worksheetPart, "A", 1).CellValue = new(1);
        GetOrAddCell(worksheetPart, "A", 2).CellValue = new(2);
        var cell = GetOrAddCell(worksheetPart, "A", 3);
        cell.CellValue = new(7);

        SetFormula(workbookPart, cell, "SUM(A1:A2)");

        await Assert.That(cell.CellFormula!.Text).IsEqualTo("SUM(A1:A2)");
        await Assert.That(cell.CellValue).IsNull();
        await GuideAssert.IsValid(document);

        workbookPart.AddNewPart<CalculationChainPart>().CalculationChain = new(new CalculationCell { CellReference = "A3", SheetId = 1 });
        DeleteCalculationChain(workbookPart);
        await Assert.That(workbookPart.CalculationChainPart).IsNull();
        await GuideAssert.IsValid(document);
    }

    #region ExcelMergeCells

    static void Merge(WorksheetPart worksheetPart, string range)
    {
        var worksheet = worksheetPart.Worksheet!;
        var mergeCells = worksheet.GetFirstChild<MergeCells>();
        if (mergeCells is null)
        {
            mergeCells = new();

            // Unlike AppendChild, this puts it where the schema wants it
            worksheet.AddChild(mergeCells);
        }

        mergeCells.AppendChild(
            new MergeCell
            {
                Reference = range
            });
        mergeCells.Count = (uint) mergeCells.ChildElements.Count;
    }

    #endregion

    #region ExcelConditionalFormatting

    static void AddColorScale(WorksheetPart worksheetPart, string range) =>
        worksheetPart.Worksheet!.AddChild(
            new ConditionalFormatting(
                new ConditionalFormattingRule(
                    new ColorScale(
                        new ConditionalFormatValueObject
                        {
                            Type = ConditionalFormatValueObjectValues.Min
                        },
                        new ConditionalFormatValueObject
                        {
                            Type = ConditionalFormatValueObjectValues.Max
                        },
                        new Color
                        {
                            Rgb = "FFFFFFFF"
                        },
                        new Color
                        {
                            Rgb = "FF63BE7B"
                        }))
                {
                    Type = ConditionalFormatValues.ColorScale,
                    Priority = 1
                })
            {
                SequenceOfReferences = new()
                {
                    InnerText = range
                }
            });

    #endregion

    #region ExcelAddTable

    static void AddTable(WorksheetPart worksheetPart, uint id, string name, string range, string[] columns)
    {
        var part = worksheetPart.AddNewPart<TableDefinitionPart>();
        part.Table = new(
            new AutoFilter
            {
                Reference = range
            },
            new TableColumns(
                columns.Select(
                    (column, index) => new TableColumn
                    {
                        Id = (uint) index + 1,
                        Name = column
                    }))
            {
                Count = (uint) columns.Length
            },
            new TableStyleInfo
            {
                Name = "TableStyleMedium2",
                ShowRowStripes = true
            })
        {
            // The id and the name have to be unique in the workbook
            Id = id,
            Name = name,
            DisplayName = name,
            Reference = range
        };

        var worksheet = worksheetPart.Worksheet!;
        var tableParts = worksheet.GetFirstChild<TableParts>();
        if (tableParts is null)
        {
            tableParts = new();
            worksheet.AddChild(tableParts);
        }

        tableParts.AppendChild(
            new TablePart
            {
                Id = worksheetPart.GetIdOfPart(part)
            });
        tableParts.Count = (uint) tableParts.ChildElements.Count;
    }

    #endregion

    #region ExcelAddChart

    static void AddColumnChart(WorksheetPart worksheetPart, string title, string categories, string values)
    {
        var drawingsPart = worksheetPart.DrawingsPart;
        if (drawingsPart is null)
        {
            drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing = new();
            worksheetPart.Worksheet!.AddChild(
                new Drawing
                {
                    Id = worksheetPart.GetIdOfPart(drawingsPart)
                });
        }

        // The axes refer to each other, and the chart refers to both
        const uint categoryAxis = 1;
        const uint valueAxis = 2;

        var chartPart = drawingsPart.AddNewPart<ChartPart>();
        chartPart.ChartSpace = new(
            new C.Chart(
                new C.Title(
                    new C.ChartText(
                        new C.RichText(
                            new A.BodyProperties(),
                            new A.Paragraph(new A.Run(new A.Text(title))))),
                    new C.Overlay
                    {
                        Val = false
                    }),
                new C.PlotArea(
                    new C.BarChart(
                        new C.BarDirection
                        {
                            Val = C.BarDirectionValues.Column
                        },
                        new C.BarGrouping
                        {
                            Val = C.BarGroupingValues.Clustered
                        },
                        new C.BarChartSeries(
                            new C.Index
                            {
                                Val = 0
                            },
                            new C.Order
                            {
                                Val = 0
                            },
                            // Such as Sales!$A$2:$A$4
                            new C.CategoryAxisData(new C.StringReference(new C.Formula(categories))),
                            new C.Values(new C.NumberReference(new C.Formula(values)))),
                        new C.AxisId
                        {
                            Val = categoryAxis
                        },
                        new C.AxisId
                        {
                            Val = valueAxis
                        }),
                    new C.CategoryAxis(
                        new C.AxisId
                        {
                            Val = categoryAxis
                        },
                        new C.Scaling(),
                        new C.Delete
                        {
                            Val = false
                        },
                        new C.AxisPosition
                        {
                            Val = C.AxisPositionValues.Bottom
                        },
                        new C.CrossingAxis
                        {
                            Val = valueAxis
                        }),
                    new C.ValueAxis(
                        new C.AxisId
                        {
                            Val = valueAxis
                        },
                        new C.Scaling(),
                        new C.Delete
                        {
                            Val = false
                        },
                        new C.AxisPosition
                        {
                            Val = C.AxisPositionValues.Left
                        },
                        new C.MajorGridlines(),
                        new C.CrossingAxis
                        {
                            Val = categoryAxis
                        }))));

        var drawing = drawingsPart.WorksheetDrawing!;
        var id = drawing
            .Descendants<XDR.NonVisualDrawingProperties>()
            .Select(_ => _.Id!.Value)
            .DefaultIfEmpty(1u)
            .Max() + 1;
        drawing.AppendChild(
            new XDR.TwoCellAnchor(
                // Columns and rows start at 0 here, so this is from D2 to L17
                new XDR.FromMarker(
                    new XDR.ColumnId("3"),
                    new XDR.ColumnOffset("0"),
                    new XDR.RowId("1"),
                    new XDR.RowOffset("0")),
                new XDR.ToMarker(
                    new XDR.ColumnId("11"),
                    new XDR.ColumnOffset("0"),
                    new XDR.RowId("16"),
                    new XDR.RowOffset("0")),
                new XDR.GraphicFrame(
                    new XDR.NonVisualGraphicFrameProperties(
                        new XDR.NonVisualDrawingProperties
                        {
                            Id = id,
                            Name = title
                        },
                        new XDR.NonVisualGraphicFrameDrawingProperties()),
                    new XDR.Transform(
                        new A.Offset
                        {
                            X = 0,
                            Y = 0
                        },
                        new A.Extents
                        {
                            Cx = 0,
                            Cy = 0
                        }),
                    new A.Graphic(
                        new A.GraphicData(
                            new C.ChartReference
                            {
                                Id = drawingsPart.GetIdOfPart(chartPart)
                            })
                        {
                            Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart"
                        })),
                new XDR.ClientData()));
    }

    #endregion

    [Test]
    public async Task WorksheetContent()
    {
        using var document = CreateDocument(out var worksheetPart);
        string[,] texts =
        {
            { "State", "Sales" },
            { "Hawaii", "10" },
            { "Ohio", "20" }
        };
        for (var i = 0; i < 3; i++)
        {
            var name = GetOrAddCell(worksheetPart, "A", (uint) i + 1);
            name.DataType = CellValues.InlineString;
            name.InlineString = new(new Text(texts[i, 0]));
            var sales = GetOrAddCell(worksheetPart, "B", (uint) i + 1);
            if (i == 0)
            {
                sales.DataType = CellValues.InlineString;
                sales.InlineString = new(new Text(texts[i, 1]));
            }
            else
            {
                sales.CellValue = new(texts[i, 1]);
            }
        }

        // Not in the order of the schema, so each has to find its place
        AddTable(worksheetPart, 1, "SalesTable", "A1:B3", ["State", "Sales"]);
        AddColumnChart(worksheetPart, "Sales", "Sales!$A$2:$A$3", "Sales!$B$2:$B$3");
        AddColumnChart(worksheetPart, "Again", "Sales!$A$2:$A$3", "Sales!$B$2:$B$3");
        AddColorScale(worksheetPart, "B2:B3");
        Merge(worksheetPart, "A5:B5");
        Merge(worksheetPart, "A6:B6");

        await Assert.That(worksheetPart.Worksheet!.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(
            ["sheetData", "mergeCells", "conditionalFormatting", "drawing", "tableParts"],
            CollectionOrdering.Matching);
        await Assert.That(worksheetPart.DrawingsPart!.ChartParts).Count().IsEqualTo(2);
        await GuideAssert.IsValid(document);
    }

    #region ExcelAddDefinedName

    static void AddDefinedName(WorkbookPart workbookPart, string name, string reference)
    {
        var workbook = workbookPart.Workbook!;
        workbook.DefinedNames ??= new();
        workbook.DefinedNames.AppendChild(
            // The $ signs matter, because a name without them moves with the cell that uses it
            new DefinedName(reference)
            {
                Name = name
            });
    }

    #endregion

    static void ReadDefinedNames(WorkbookPart workbookPart)
    {
        #region ExcelReadDefinedNames

        foreach (var name in workbookPart.Workbook!.DefinedNames?.Elements<DefinedName>() ?? [])
        {
            Console.WriteLine($"{name.Name}: {name.Text}");
        }

        #endregion
    }

    [Test]
    public async Task DefinedNames()
    {
        using var document = CreateDocument(out _);

        AddDefinedName(document.WorkbookPart!, "TaxRate", "Sales!$B$1");
        ReadDefinedNames(document.WorkbookPart!);

        await Assert.That(TestContext.Current!.GetStandardOutput().Trim()).IsEqualTo("TaxRate: Sales!$B$1");
        await GuideAssert.IsValid(document);
    }

    #region ExcelHidden

    static IEnumerable<string> HiddenWorksheets(WorkbookPart workbookPart) =>
        workbookPart.Workbook!.Sheets!
            .Elements<Sheet>()
            // VeryHidden isn't in the list that Excel offers to show again
            .Where(_ => _.State?.Value is { } state && (state == SheetStateValues.Hidden || state == SheetStateValues.VeryHidden))
            .Select(_ => _.Name!.Value!);

    static IEnumerable<uint> HiddenRows(WorksheetPart worksheetPart) =>
        worksheetPart.Worksheet!
            .Descendants<Row>()
            .Where(_ => _.Hidden?.Value ?? false)
            .Select(_ => _.RowIndex!.Value);

    // One Column element can be for many columns, so these are the numbers of the first and last
    static IEnumerable<(uint First, uint Last)> HiddenColumns(WorksheetPart worksheetPart) =>
        worksheetPart.Worksheet!
            .Descendants<Column>()
            .Where(_ => _.Hidden?.Value ?? false)
            .Select(_ => (_.Min!.Value, _.Max!.Value));

    #endregion

    [Test]
    public async Task Hidden()
    {
        using var document = CreateDocument(out var worksheetPart);
        var workbookPart = document.WorkbookPart!;
        foreach (var state in new[] { SheetStateValues.Visible, SheetStateValues.Hidden, SheetStateValues.VeryHidden })
        {
            AddWorksheet(workbookPart, $"Sheet {workbookPart.WorksheetParts.Count()}");
            workbookPart.Workbook!.Sheets!.Elements<Sheet>().Last().State = state;
        }

        var names = workbookPart.Workbook!.Sheets!.Elements<Sheet>().Skip(2).Select(_ => _.Name!.Value!);
        GetOrAddCell(worksheetPart, "A", 1);
        GetOrAddCell(worksheetPart, "A", 3).Ancestors<Row>().Single().Hidden = true;
        worksheetPart.Worksheet!.AddChild(
            new Columns(
                new Column
                {
                    Min = 2,
                    Max = 4,
                    Hidden = true
                }));

        await Assert.That(HiddenWorksheets(workbookPart)).IsEquivalentTo(names, CollectionOrdering.Matching);
        await Assert.That(HiddenRows(worksheetPart)).IsEquivalentTo([3u], CollectionOrdering.Matching);
        await Assert.That(HiddenColumns(worksheetPart)).IsEquivalentTo([(2u, 4u)], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    static SpreadsheetDocument CreateDocument(out WorksheetPart worksheetPart)
    {
        var stream = new MemoryStream();
        CreateWorkbook(stream);
        var document = SpreadsheetDocument.Open(stream, isEditable: true);
        worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
        return document;
    }
}
