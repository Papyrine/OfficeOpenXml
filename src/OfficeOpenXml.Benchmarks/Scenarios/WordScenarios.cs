using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Tests;
#if UPSTREAM
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
#else
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// What apps commonly do with Word documents. The existing one is a report of 678 paragraphs.
/// </summary>
[Config(typeof(ComparisonConfig))]
public class WordScenarios
{
    byte[] file;

    [GlobalSetup]
    public void Setup() => file = ScenarioFiles.Read(TestAssets.TestFiles.Complex0docx);

    /// <summary>
    /// 20 headings, 100 paragraphs and a table of 50 rows.
    /// </summary>
    [Benchmark]
    public long Create()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var body = new Body();
            for (var section = 1; section <= 20; section++)
            {
                body.AppendChild(
                    new Paragraph(
                        new ParagraphProperties(
                            new KeepNext(),
                            new SpacingBetweenLines
                            {
                                Before = "240",
                                After = "120"
                            }),
                        new Run(
                            new RunProperties(
                                new Bold(),
                                new FontSize
                                {
                                    Val = "28"
                                }),
                            new Text($"Section {section}"))));
                for (var paragraph = 1; paragraph <= 5; paragraph++)
                {
                    body.AppendChild(
                        new Paragraph(
                            new Run(
                                new Text($"Paragraph {paragraph} of section {section}. ")
                                {
                                    Space = SpaceProcessingModeValues.Preserve
                                }),
                            new Run(
                                new RunProperties(new Italic()),
                                new Text("The quick brown fox jumps over the lazy dog."))));
                }
            }

            body.AppendChild(BuildTable());
            document.AddMainDocumentPart().Document = new(body);
        }

        return stream.Length;
    }

    static Table BuildTable()
    {
        var table = new Table(
            new TableProperties(
                new TableWidth
                {
                    Width = "5000",
                    Type = TableWidthUnitValues.Pct
                }),
            new TableGrid(
                new GridColumn(),
                new GridColumn(),
                new GridColumn(),
                new GridColumn()));
        for (var rowIndex = 1; rowIndex <= 50; rowIndex++)
        {
            var row = new TableRow();
            for (var column = 1; column <= 4; column++)
            {
                row.AppendChild(
                    new TableCell(
                        new Paragraph(
                            new Run(
                                new Text($"Row {rowIndex}, column {column}")))));
            }

            table.AppendChild(row);
        }

        return table;
    }

    [Benchmark]
    public int ReadText()
    {
        using var stream = new MemoryStream(file);
        using var document = WordprocessingDocument.Open(stream, false);
        var length = 0;
        foreach (var paragraph in document.MainDocumentPart.Document.Body.Descendants<Paragraph>())
        {
            length += paragraph.InnerText.Length;
        }

        return length;
    }

    /// <summary>
    /// Fills in a template and saves it.
    /// </summary>
    [Benchmark]
    public long ReplaceText()
    {
        using var stream = ScenarioFiles.ToEditableStream(file);
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            foreach (var text in document.MainDocumentPart.Document.Body.Descendants<Text>())
            {
                if (text.Text.Contains("the"))
                {
                    text.Text = text.Text.Replace("the", "that");
                }
            }
        }

        return stream.Length;
    }

    [Benchmark]
    public int Validate()
    {
        using var stream = new MemoryStream(file);
        using var document = WordprocessingDocument.Open(stream, false);
        return new OpenXmlValidator().Validate(document).Count();
    }
}
