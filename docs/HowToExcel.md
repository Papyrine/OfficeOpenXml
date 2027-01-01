# How to read and write Excel workbooks

Examples with the element classes in `OfficeOpenXml.Spreadsheet`.

To only write a workbook, such as an export with many rows, the `StreamingWorkbookBuilder` in [`OfficeOpenXml.Streaming`](Streaming.md#workbook) takes less code and less memory.

This guide is based on [Microsoft's documentation](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/overview) of the Open XML SDK, from [OfficeDev/open-xml-docs](https://github.com/OfficeDev/open-xml-docs). The text is new, and the code is adapted to this library and tested with it.

* [How a workbook is structured](#how-a-workbook-is-structured)
* Worksheets: [create](#create-a-workbook), [add](#add-a-worksheet), [find](#find-a-worksheet), [hidden](#find-hidden-worksheets-rows-and-columns)
* Cells: [find or add](#find-or-add-a-cell), [write](#write-values), [read](#read-values), [large worksheets](#read-a-large-worksheet), [merge](#merge-cells)
* Formulas: [set](#set-a-formula), [defined names](#name-a-cell-or-range)
* [Tables](#add-a-table), [conditional formatting](#add-conditional-formatting) and [charts](#add-a-chart)

For opening and saving, and for properties such as the title, see [Opening files and working with parts](HowToPackages.md). For threaded comments, see [Samples](Samples.md#threaded-comments-in-excel).

The code uses `OfficeOpenXml`, `OfficeOpenXml.Packaging` and these:

<!-- snippet: ExcelUsings -->
<a id='snippet-ExcelUsings'></a>
```cs
using OfficeOpenXml.Spreadsheet;
using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;
using XDR = OfficeOpenXml.Drawing.Spreadsheet;
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L1-L8' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelUsings' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## How a workbook is structured

The workbook part has the list of worksheets, and each worksheet is a part of its own:

| Part | What it has |
|---|---|
| `WorkbookPart` | The names and the order of the worksheets, and defined names |
| `WorksheetParts` | The rows and cells of each worksheet |
| `SharedStringTablePart` | Text that is used in cells. A cell has the position of its text in this list |
| `WorkbookStylesPart` | Fonts, fills, borders and number formats. A cell has the position of its format in this list |
| `CalculationChainPart` | The order in which Excel last calculated the formulas |

`WorksheetPart` also leads to the parts for the tables, charts and comments of its worksheet.

A worksheet only has the rows and cells with something in them:

```xml
<x:worksheet>
  <x:sheetData>                              <!-- SheetData -->
    <x:row r="2">                            <!-- Row -->
      <x:c r="A2" t="s"><x:v>0</x:v></x:c>   <!-- Cell with the first shared string -->
      <x:c r="C2"><x:v>12.5</x:v></x:c>      <!-- Cell with a number -->
    </x:row>
  </x:sheetData>
</x:worksheet>
```

So the third cell of a row isn't always in column C, and the second row isn't always row 2. Use `RowIndex` and `CellReference`. Excel always writes both, but the format allows leaving them out, and some other programs do. The code below expects them.


## Create a workbook

<!-- snippet: ExcelCreate -->
<a id='snippet-ExcelCreate'></a>
```cs
static void CreateWorkbook(Stream stream)
{
    using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
    var workbookPart = document.AddWorkbookPart();
    workbookPart.Workbook = new();

    // Excel doesn't open a workbook without a worksheet
    AddWorksheet(workbookPart, "Sales");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L18-L30' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelCreate' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Add a worksheet

<!-- snippet: ExcelAddWorksheet -->
<a id='snippet-ExcelAddWorksheet'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L32-L58' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelAddWorksheet' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A name has at most 31 characters, none of them `\ / ? * [ ] :`, and has to be unique without regard to case.


## Find a worksheet

<!-- snippet: ExcelGetWorksheet -->
<a id='snippet-ExcelGetWorksheet'></a>
```cs
static WorksheetPart GetWorksheetPart(WorkbookPart workbookPart, string name)
{
    var sheet = workbookPart.Workbook!.Sheets!
        .Elements<Sheet>()
        .Single(_ => string.Equals(_.Name?.Value, name, StringComparison.OrdinalIgnoreCase));
    return (WorksheetPart) workbookPart.GetPartById(sheet.Id!.Value!);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L60-L70' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelGetWorksheet' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`WorkbookPart.WorksheetParts` isn't in the order of the tabs, so the first one there doesn't have to be the first one in Excel.


## Find or add a cell

<!-- snippet: ExcelGetCell -->
<a id='snippet-ExcelGetCell'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L87-L133' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelGetCell' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This goes through the rows each time, so for many cells it is slow. Create those rows in order, and append them.


## Write values

<!-- snippet: ExcelWriteCells -->
<a id='snippet-ExcelWriteCells'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L156-L175' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelWriteCells' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Text can also be a shared string, which is what Excel writes. `InlineString` has the same effect and needs no second part. Excel changes it to a shared string when it saves the workbook.

A date needs a format, or Excel shows it as a number:

<!-- snippet: ExcelDateFormat -->
<a id='snippet-ExcelDateFormat'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L178-L216' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelDateFormat' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This adds a format every time, so keep the index and use it for all of the dates. Excel shows `####` for a date when its column is too narrow, so also set the `Width` of that `Column`.


## Read values

<!-- snippet: ExcelReadCells -->
<a id='snippet-ExcelReadCells'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L218-L248' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelReadCells' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Read the shared strings once, and pass them to `ReadCell` for each cell:

<!-- snippet: ExcelReadCellsUsage -->
<a id='snippet-ExcelReadCellsUsage'></a>
```cs
var sharedStrings = ReadSharedStrings(workbookPart);
foreach (var cell in worksheetPart.Worksheet!.Descendants<Cell>())
{
    Console.WriteLine($"{cell.CellReference}: {ReadCell(cell, sharedStrings)}");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L252-L260' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelReadCellsUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Whether a number is a date only shows in the format of the cell. `DateTime.FromOADate` converts it, unless the workbook counts from 1904, which `WorkbookProperties.Date1904` says.


## Read a large worksheet

`WorksheetPart.Worksheet` reads the whole worksheet into memory. This reads one row at a time:

<!-- snippet: ExcelReadRows -->
<a id='snippet-ExcelReadRows'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L286-L306' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelReadRows' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

It reads what is in the file, so save changes to the worksheet first. Don't use `WorksheetPart.Worksheet` for the same worksheet, because that has all of it in memory again.


## Set a formula

<!-- snippet: ExcelFormula -->
<a id='snippet-ExcelFormula'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L323-L339' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelFormula' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A formula is written without the `=`, with the English names of functions, and with commas between the arguments, whatever the language of Excel is.

This library doesn't calculate. The result of a formula in a file is the one that the last program to calculate it has stored, so after changing a cell, the formulas that use it have old results until Excel opens the workbook.

After removing a formula, also delete the calculation chain, which still has its cell. Excel creates a new one:

<!-- snippet: ExcelDeleteCalculationChain -->
<a id='snippet-ExcelDeleteCalculationChain'></a>
```cs
static void DeleteCalculationChain(WorkbookPart workbookPart)
{
    if (workbookPart.CalculationChainPart is { } chain)
    {
        workbookPart.DeletePart(chain);
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L341-L351' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelDeleteCalculationChain' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Name a cell or range

<!-- snippet: ExcelAddDefinedName -->
<a id='snippet-ExcelAddDefinedName'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L680-L694' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelAddDefinedName' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

For example `AddDefinedName(workbookPart, "TaxRate", "Sales!$B$1")`. Put the name of the worksheet in `'` when it has spaces, as in `'Sales 2027'!$B$1`.

Reading them:

<!-- snippet: ExcelReadDefinedNames -->
<a id='snippet-ExcelReadDefinedNames'></a>
```cs
foreach (var name in workbookPart.Workbook!.DefinedNames?.Elements<DefinedName>() ?? [])
{
    Console.WriteLine($"{name.Name}: {name.Text}");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L698-L705' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelReadDefinedNames' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Names that start with `_xlnm.` are from Excel itself, such as `_xlnm.Print_Area`.


## Merge cells

<!-- snippet: ExcelMergeCells -->
<a id='snippet-ExcelMergeCells'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L375-L397' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelMergeCells' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Excel shows the value of the top left cell. The values of the others stay in the file, and ranges that overlap make it damaged.


## Find hidden worksheets, rows and columns

<!-- snippet: ExcelHidden -->
<a id='snippet-ExcelHidden'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L720-L742' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelHidden' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Rows that a filter hides are also found.


## Add a table

<!-- snippet: ExcelAddTable -->
<a id='snippet-ExcelAddTable'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L435-L484' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelAddTable' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The first row of the range has to have the same text as `columns`, as text and not as numbers, or Excel reports the file as damaged.


## Add conditional formatting

This colors cells from white to green, by their value:

<!-- snippet: ExcelConditionalFormatting -->
<a id='snippet-ExcelConditionalFormatting'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L399-L433' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelConditionalFormatting' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Rules of the same worksheet each need their own `Priority`. Rules that change the font or fill of cells refer to a format in `Stylesheet.DifferentialFormats`.


## Add a chart

<!-- snippet: ExcelAddChart -->
<a id='snippet-ExcelAddChart'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ExcelGuide.cs#L486-L636' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelAddChart' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`categories` and `values` are ranges with the name of the worksheet, such as `Sales!$A$2:$A$4`. Excel reads the values from there when it opens the workbook. Other programs may need a copy of them in the chart, in `StringCache` and `NumberingCache`.

Chart types that Office 2016 added, such as sunburst, use other elements. See the [sunburst sample](/src/OfficeOpenXml.Tests/Samples/SunburstChartSample.cs).
