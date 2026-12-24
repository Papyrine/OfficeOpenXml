#nullable enable

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Uses both sets of names in one file, which only compiles if the alias props works.
/// </summary>
/// <remarks>
/// This project sets OfficeOpenXmlAliases and imports the props, which a consumer gets from the
/// package. Note what is absent: OfficeOpenXml.Word is not imported. That is the point of the aliases —
/// the bare names never enter scope, so Paragraph keeps meaning the element and WParagraph means the
/// one in OfficeOpenXml.Word.
/// </remarks>
public class AliasTests
{
    [Test]
    public async Task BothSetsOfNamesInOneFile()
    {
        using var document = WDocument.Create();
        document.Body.AppendElement(ElementParagraph());
        document.Body.AppendElement(WrappedParagraph());
        document.Body.AppendElement(WrappedTable());
        document.Styles.EnsureBuiltIn(WBuiltInStyle.TableGrid);
        var bytes = document.ToArray();

        DocumentAssert.IsValid(bytes);
        await Assert.That(DescribeFirstParagraph(bytes)).IsEqualTo("built with elements in Calibri");

        // The three above, and the one that has to follow a table.
        using var stream = new MemoryStream(bytes);
        using var package = WordprocessingDocument.Open(stream, false);
        await Assert.That(package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Count()).IsEqualTo(3);
    }

    static Paragraph ElementParagraph() =>
        new(new Run(new Text("built with elements")));

    static Paragraph WrappedParagraph()
    {
        var paragraph = new WParagraph("built with OfficeOpenXml.Word")
        {
            Format =
            {
                Alignment = WParagraphAlignment.Center
            }
        };
        paragraph.AddRun("and bold").Font.Bold = WToggle.On;
        return paragraph.ToOpenXml();
    }

    static Table WrappedTable() =>
        WTable.Create()
            .Width(WWidth.Percent(100))
            .Borders(WBorderStyle.Single, WLength.FromPoints(0.5), WColor.Black)
            .Row("a", "b")
            .ToOpenXml();

    static string DescribeFirstParagraph(byte[] bytes)
    {
        using var document = WDocumentView.Open(bytes);
        var paragraph = document.Body.Paragraphs.First();

        var font = document.Formatting.FontFor(paragraph.Runs.First(), paragraph);
        return $"{paragraph.Text} in {NameOf(font)}";
    }

    // The prefix goes after the I of an interface
    static string NameOf(IWFontView font) =>
        font.Name ?? "the default font";
}
