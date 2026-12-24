using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Tests;
#if UPSTREAM
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
#else
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// What apps commonly do with workbooks. The existing one has a worksheet of 2,501 rows and 37,523 cells.
/// </summary>
[Config(typeof(ComparisonConfig))]
public class SpreadsheetScenarios
{
    const int columns = 10;

    byte[] file;

    [GlobalSetup]
    public void Setup() => file = ScenarioFiles.Read(TestAssets.TestDataStorage.V2FxTestFiles.Bvt.PerformanceEng);

    /// <summary>
    /// Builds the whole worksheet in memory: 1,000 rows of 10 cells.
    /// </summary>
    [Benchmark]
    public long Create() =>
        CreateWorkbook(
            part =>
            {
                var data = new SheetData();
                for (var rowIndex = 1; rowIndex <= 1_000; rowIndex++)
                {
                    var row = BuildRow(rowIndex);
                    for (var column = 0; column < columns; column++)
                    {
                        row.AppendChild(BuildCell(rowIndex, column));
                    }

                    data.AppendChild(row);
                }

                part.Worksheet = new(data);
            });

    /// <summary>
    /// Writes the worksheet with <see cref="OpenXmlWriter"/>, as large exports do: 10,000 rows of 10 cells.
    /// </summary>
    [Benchmark]
    public long CreateWithWriter() =>
        CreateWorkbook(
            part =>
            {
                using var writer = OpenXmlWriter.Create(part);
                writer.WriteStartElement(new Worksheet());
                writer.WriteStartElement(new SheetData());
                for (var rowIndex = 1; rowIndex <= 10_000; rowIndex++)
                {
                    writer.WriteStartElement(BuildRow(rowIndex));
                    for (var column = 0; column < columns; column++)
                    {
                        writer.WriteElement(BuildCell(rowIndex, column));
                    }

                    writer.WriteEndElement();
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
            });

    static long CreateWorkbook(Action<WorksheetPart> writeWorksheet)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            writeWorksheet(worksheetPart);
            workbookPart.Workbook = new(
                new Sheets(
                    new Sheet
                    {
                        Name = "Sheet1",
                        SheetId = 1,
                        Id = workbookPart.GetIdOfPart(worksheetPart)
                    }));
        }

        return stream.Length;
    }

    static Row BuildRow(int rowIndex) =>
        new()
        {
            RowIndex = (uint) rowIndex
        };

    // Half of the columns are numbers and half are text
    static Cell BuildCell(int rowIndex, int column)
    {
        var cell = new Cell
        {
            CellReference = $"{(char) ('A' + column)}{rowIndex}"
        };
        if (column % 2 == 0)
        {
            cell.DataType = CellValues.Number;
            cell.CellValue = new(rowIndex * columns + column);
        }
        else
        {
            cell.DataType = CellValues.String;
            cell.CellValue = new($"Text {rowIndex}");
        }

        return cell;
    }

    [Benchmark]
    public int ReadCells()
    {
        using var stream = new MemoryStream(file);
        using var document = SpreadsheetDocument.Open(stream, false);
        return ReadCells(document);
    }

    static int ReadCells(SpreadsheetDocument document)
    {
        var workbookPart = document.WorkbookPart;
        var strings = ReadSharedStrings(workbookPart);
        var length = 0;
        foreach (var cell in FirstWorksheet(workbookPart).Worksheet.Descendants<Cell>())
        {
            length += ReadCell(cell, strings).Length;
        }

        return length;
    }

    /// <summary>
    /// Reads the cells with <see cref="OpenXmlReader"/>, so that they aren't all in memory.
    /// </summary>
    [Benchmark]
    public int ReadCellsWithReader()
    {
        using var stream = new MemoryStream(file);
        using var document = SpreadsheetDocument.Open(stream, false);
        var workbookPart = document.WorkbookPart;
        var strings = ReadSharedStrings(workbookPart);
        var length = 0;
        using var reader = OpenXmlReader.Create(FirstWorksheet(workbookPart));
        while (reader.Read())
        {
            if (reader.ElementType == typeof(Cell))
            {
                length += ReadCell((Cell) reader.LoadCurrentElement(), strings).Length;
            }
        }

        return length;
    }

    static WorksheetPart FirstWorksheet(WorkbookPart workbookPart)
    {
        var sheet = workbookPart.Workbook.Sheets.Elements<Sheet>().First();
        return (WorksheetPart) workbookPart.GetPartById(sheet.Id);
    }

    static string[] ReadSharedStrings(WorkbookPart workbookPart) =>
        workbookPart.SharedStringTablePart.SharedStringTable
            .Elements<SharedStringItem>()
            .Select(_ => _.InnerText)
            .ToArray();

    static string ReadCell(Cell cell, string[] strings)
    {
        var value = cell.CellValue?.Text ?? "";
        if (cell.DataType?.Value == CellValues.SharedString)
        {
            return strings[int.Parse(value)];
        }

        return value;
    }

    /// <summary>
    /// Reads the cells of a workbook that is open for editing, without changing any.
    /// </summary>
    [Benchmark]
    public int ReadCellsOfEditable()
    {
        using var stream = ScenarioFiles.ToEditableStream(file);
        using var document = SpreadsheetDocument.Open(stream, true);
        return ReadCells(document);
    }

    /// <summary>
    /// Changes one cell and saves the workbook.
    /// </summary>
    [Benchmark]
    public long UpdateCell()
    {
        using var stream = ScenarioFiles.ToEditableStream(file);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var worksheet = FirstWorksheet(document.WorkbookPart).Worksheet;
            var cell = worksheet.Descendants<Cell>().First(_ => _.CellReference == "B100");
            cell.DataType = CellValues.String;
            cell.CellValue = new("Changed");
        }

        return stream.Length;
    }
}
