using System.Globalization;
#if UPSTREAM
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
#else
using OfficeOpenXml.Spreadsheet;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// How much memory a worksheet takes while all of it is loaded. BenchmarkDotNet doesn't measure that: it reports what
/// was allocated, and much of that is garbage once the worksheet is read.
/// </summary>
/// <remarks>
/// Not a benchmark. Run it with <c>retained</c> as the first argument, optionally followed by row counts, and add
/// <c>-p:Upstream=true</c> to measure upstream's package.
/// </remarks>
static class RetainedMemory
{
    const int columns = 10;

    public static void Run(string[] arguments)
    {
        var rowCounts = arguments
            .Skip(1)
            .Select(_ => int.Parse(_, CultureInfo.InvariantCulture))
            .ToList();
        if (rowCounts.Count == 0)
        {
            rowCounts = [5_000, 20_000, 50_000];
        }

        Console.WriteLine(typeof(Cell).Assembly.GetName().Name);
        Console.WriteLine("| Rows | Elements | Loaded | For each element | After reading every attribute | For each element |");
        Console.WriteLine("|--:|--:|--:|--:|--:|--:|");
        foreach (var rows in rowCounts)
        {
            Measure(rows);
        }
    }

    static void Measure(int rows)
    {
        using var stream = new MemoryStream(CreateWorkbook(rows));
        using var document = SpreadsheetDocument.Open(stream, false);
        var part = document.WorkbookPart!.WorksheetParts.First();

        var before = GC.GetTotalMemory(true);
        var worksheet = part.Worksheet!;
        var loaded = GC.GetTotalMemory(true) - before;

        var elements = 0;
        foreach (var element in worksheet.Descendants())
        {
            elements++;
            switch (element)
            {
                case Row row:
                    _ = row.RowIndex?.Value;
                    break;
                case Cell cell:
                    _ = cell.CellReference?.Value;
                    _ = cell.DataType?.Value;
                    break;
            }
        }

        var read = GC.GetTotalMemory(true) - before;
        GC.KeepAlive(worksheet);

        Console.WriteLine(
            string.Format(
                CultureInfo.InvariantCulture,
                "| {0:N0} | {1:N0} | {2:F1} MB | {3:F0} B | {4:F1} MB | {5:F0} B |",
                rows,
                elements,
                loaded / 1048576.0,
                (double) loaded / elements,
                read / 1048576.0,
                (double) read / elements));
    }

    // Half of the columns are numbers and half are text
    static byte[] CreateWorkbook(int rows)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            using (var writer = OpenXmlWriter.Create(worksheetPart))
            {
                writer.WriteStartElement(new Worksheet());
                writer.WriteStartElement(new SheetData());
                for (var rowIndex = 1; rowIndex <= rows; rowIndex++)
                {
                    writer.WriteStartElement(
                        new Row
                        {
                            RowIndex = (uint) rowIndex
                        });
                    for (var column = 0; column < columns; column++)
                    {
                        var cell = new Cell
                        {
                            CellReference = $"{(char) ('A' + column)}{rowIndex}"
                        };
                        if (column % 2 == 0)
                        {
                            cell.CellValue = new(rowIndex * columns + column);
                        }
                        else
                        {
                            cell.DataType = CellValues.String;
                            cell.CellValue = new($"Text {rowIndex}");
                        }

                        writer.WriteElement(cell);
                    }

                    writer.WriteEndElement();
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
            }

            workbookPart.Workbook = new(
                new Sheets(
                    new Sheet
                    {
                        Name = "Sheet1",
                        SheetId = 1,
                        Id = workbookPart.GetIdOfPart(worksheetPart)
                    }));
        }

        return stream.ToArray();
    }
}
