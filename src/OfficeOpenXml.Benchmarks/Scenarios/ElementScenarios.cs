#if UPSTREAM
using DocumentFormat.OpenXml.Wordprocessing;
using Cell = DocumentFormat.OpenXml.Spreadsheet.Cell;
using Row = DocumentFormat.OpenXml.Spreadsheet.Row;
using SheetData = DocumentFormat.OpenXml.Spreadsheet.SheetData;
#else
using OfficeOpenXml.Wordprocessing;
using Cell = OfficeOpenXml.Spreadsheet.Cell;
using Row = OfficeOpenXml.Spreadsheet.Row;
using SheetData = OfficeOpenXml.Spreadsheet.SheetData;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// What is done for nearly every element of a document, so that small costs add up.
/// </summary>
[Config(typeof(ComparisonConfig))]
public class ElementScenarios
{
    RunProperties runProperties = null!;
    Body manyParagraphs = null!;
    Body formattedParagraphs = null!;
    SheetData sheetData = null!;

    [GlobalSetup]
    public void Setup()
    {
        runProperties = BuildRunProperties();
        manyParagraphs = new();

        for (var index = 0; index < 1_000; index++)
        {
            manyParagraphs.AppendChild(new Paragraph());
        }

        formattedParagraphs = BuildParagraphs();
        sheetData = new();

        for (var rowIndex = 0; rowIndex < 1_000; rowIndex++)
        {
            var row = new Row();

            for (var index = 0; index < 10; index++)
            {
                row.AppendChild(BuildCell());
            }

            sheetData.AppendChild(row);
        }
    }

    [Benchmark]
    public RunProperties BuildRunProperties() =>
        new()
        {
            RunStyle = new()
            {
                Val = "Emphasis"
            },
            RunFonts = new()
            {
                Ascii = "Calibri"
            },
            Bold = new(),
            Color = new()
            {
                Val = "FF0000"
            },
            FontSize = new()
            {
                Val = "22"
            }
        };

    [Benchmark]
    public Cell BuildCell() =>
        new()
        {
            CellValue = new("42")
        };

    [Benchmark]
    public FontSize? GetChild() => runProperties.FontSize;

    [Benchmark]
    public Italic? GetMissingChild() => runProperties.Italic;

    // The elements are new each time, because they keep what they allocate for their attributes
    [Benchmark]
    public bool HasAttributes() => new Paragraph().HasAttributes;

    /// <summary>
    /// Builds 100 paragraphs by appending one element at a time.
    /// </summary>
    [Benchmark]
    public Body AppendOneAtATime()
    {
        var body = new Body();

        for (var index = 0; index < 100; index++)
        {
            var run = new Run();
            run.Append(new Text("text"));

            var paragraph = new Paragraph();
            paragraph.Append(run);
            body.Append(paragraph);
        }

        return body;
    }

    /// <summary>
    /// Reads each of 1,000 children by its index.
    /// </summary>
    [Benchmark]
    public int ChildElementsByIndex()
    {
        // The children change each time, so that nothing is kept from the time before
        var last = manyParagraphs.LastChild;
        manyParagraphs.RemoveChild(last);
        manyParagraphs.AppendChild(last);

        var children = manyParagraphs.ChildElements;
        var count = children.Count;
        var withChildren = 0;

        for (var index = 0; index < count; index++)
        {
            if (children[index].HasChildren)
            {
                withChildren++;
            }
        }

        return withChildren;
    }

    /// <summary>
    /// Goes through 1,000 children from the last to the first.
    /// </summary>
    [Benchmark]
    public int PreviousSiblings()
    {
        var count = 0;

        for (var child = manyParagraphs.LastChild; child is not null; child = child.PreviousSibling())
        {
            count++;
        }

        return count;
    }

    /// <summary>
    /// Adds 1,000 paragraphs in front of the section properties, which have to stay the last child.
    /// </summary>
    [Benchmark]
    public Body InsertBeforeSectionProperties()
    {
        var sectionProperties = new SectionProperties();
        var body = new Body(sectionProperties);

        for (var index = 0; index < 1_000; index++)
        {
            body.InsertBefore(new Paragraph(), sectionProperties);
        }

        return body;
    }

    /// <summary>
    /// Builds and writes 100 paragraphs, whose elements have no attributes.
    /// </summary>
    [Benchmark]
    public void WriteParagraphs()
    {
        var body = BuildParagraphs();

        using var writer = XmlWriter.Create(Stream.Null);
        body.WriteTo(writer);
    }

    /// <summary>
    /// Finds the 10,000 cells of a sheet, which has 21,000 elements.
    /// </summary>
    [Benchmark]
    public int DescendantsOfSheet()
    {
        var count = 0;

        foreach (var unused in sheetData.Descendants<Cell>())
        {
            count++;
        }

        return count;
    }

    /// <summary>
    /// Finds the two runs of each of 100 paragraphs, which have seven elements each.
    /// </summary>
    [Benchmark]
    public int DescendantsOfParagraphs()
    {
        var count = 0;

        foreach (var paragraph in formattedParagraphs.ChildElements)
        {
            foreach (var unused in paragraph.Descendants<Run>())
            {
                count++;
            }
        }

        return count;
    }

    static Body BuildParagraphs()
    {
        var body = new Body();

        for (var index = 0; index < 100; index++)
        {
            body.AppendChild(
                new Paragraph(
                    new Run(
                        new RunProperties(new Bold()),
                        new Text("Bold")),
                    new Run(new Text("Plain"))));
        }

        return body;
    }
}
