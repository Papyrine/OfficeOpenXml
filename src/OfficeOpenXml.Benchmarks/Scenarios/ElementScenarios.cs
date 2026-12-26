using System.Xml;
using BenchmarkDotNet.Attributes;
#if UPSTREAM
using DocumentFormat.OpenXml.Wordprocessing;
using Cell = DocumentFormat.OpenXml.Spreadsheet.Cell;
#else
using OfficeOpenXml.Wordprocessing;
using Cell = OfficeOpenXml.Spreadsheet.Cell;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// What is done for nearly every element of a document, so that small costs add up.
/// </summary>
[Config(typeof(ComparisonConfig))]
public class ElementScenarios
{
    RunProperties runProperties = null!;

    [GlobalSetup]
    public void Setup() => runProperties = BuildRunProperties();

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
    /// Builds and writes 100 paragraphs, whose elements have no attributes.
    /// </summary>
    [Benchmark]
    public void WriteParagraphs()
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

        using var writer = XmlWriter.Create(Stream.Null);
        body.WriteTo(writer);
    }
}
