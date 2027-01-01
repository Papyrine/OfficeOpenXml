using Morph;
using Word = OfficeOpenXml.Word;

/// <summary>
/// The pages of a merged document are those of the documents in it, drawn by Morph, which has its
/// own idea of how a document is laid out and nothing of how this library merges them.
/// </summary>
/// <remarks>
/// The tests for what ends up in the file are with the library, in the tests that start with
/// <c>Append</c>.
/// </remarks>
public class AppendPageTests
{
    // Paragraphs over more than one page, with a header and a numbered list. The numbers of footnotes
    // go on through the whole document, so only one can have some.
    static byte[] Report(bool hasNote)
    {
        using var document = Word.Document.Create();
        document.Styles.EnsureBuiltIn(Word.BuiltInStyle.Heading1, Word.BuiltInStyle.TableGrid);
        document.Styles.SetDefaults(
            _ =>
            {
                _.Name = "Times New Roman";
                _.Size = 13;
            },
            _ => _.SpaceAfter = 12);
        document.Styles[Word.BuiltInStyle.Heading1]!.Font.Color = Word.Color.FromRgb(160, 0, 0);
        var section = document.Body.Section;
        section.PageSetup.SetA4();
        section.PageSetup.SetMargins(Word.Length.FromCentimeters(3));
        section.AddHeader().Paragraph("The report");
        section.AddFooter().AddParagraph(_ => _.Append("Page ").AddPageNumber());

        document.Body.Paragraph("Introduction", "Heading1");
        var list = document.Numbering.AddNumbered();
        for (var i = 0; i < 30; i++)
        {
            document.Body.Paragraph($"Paragraph {i}, which is long enough to go on over a second line of the page, because that is where a difference in width shows.");
            document.Body.AddParagraph($"Item {i}").Formatting(_ => _.List = list.At());
        }

        if (hasNote)
        {
            document.Body.AddParagraph("With a note").AddFootnote(document, _ => _.AddParagraph("The note of the report"));
        }

        document.Body.AddTable(_ => _.Style("TableGrid").Row("One", "Two").Row("Three", "Four"));
        return document.ToArray();
    }

    // Landscape, in another font, without a header.
    static byte[] Slides()
    {
        using var document = Word.Document.Create();
        document.Styles.EnsureBuiltIn(Word.BuiltInStyle.Heading1);
        document.Styles.SetDefaults(
            _ =>
            {
                _.Name = "Arial";
                _.Size = 20;
            });
        document.Styles[Word.BuiltInStyle.Heading1]!.Font.Color = Word.Color.FromRgb(0, 0, 160);
        document.Body.Section.PageSetup.SetLetter(Word.PageOrientation.Landscape);
        document.Body.Section.PageSetup.SetMargins(36);
        document.Body.Section.PageSetup.ColumnCount = 2;
        document.Body.Paragraph("First slide", "Heading1");
        var list = document.Numbering.AddNumbered();
        document.Body.AddParagraph("One").Formatting(_ => _.List = list.At());
        document.Body.AddParagraph("Two").Formatting(_ => _.List = list.At());
        document.Body.AddTable(_ => _.Row("One", "Two"));
        return document.ToArray();
    }

    // Not with ConvertToDocx, because that states no default font. Word kerns such a text, so merging
    // does as well, and Morph doesn't.
    static byte[] FromHtml()
    {
        using var document = Word.Document.Create();
        WordHtmlConverter.AppendHtml(
            document.Body.ToOpenXml(),
            """
            <h1>From a web page</h1>
            <p>Some <b>bold</b> and <i>italic</i> text, and a <a href="https://example.com">link</a>.</p>
            <ul><li>One<ul><li>Two</li></ul></li></ul>
            <table border="1"><tr><th>Name</th><td>Value</td></tr></table>
            """,
            document.MainPart);
        document.Body.Section.PageSetup.SetA4();
        return document.ToArray();
    }

    static List<byte[]> Pages(byte[] document)
    {
        using var stream = new MemoryStream(document);
        // Linux has none of the fonts of these documents, and Morph throws for a missing one
        return [.. new SkiaDocumentConverter().ConvertToImageData(stream, new() { FontFallback = _ => "Aptos" })];
    }

    static byte[] Merge(params byte[][] documents)
    {
        using var document = Word.Document.OpenForAppend(documents[0]);
        foreach (var source in documents.Skip(1))
        {
            using var view = Word.DocumentView.Open(source);
            document.Append(
                view,
                new()
                {
                    RestartPageNumbers = true
                });
        }

        return document.ToArray();
    }

    [Test]
    public async Task ThePagesStayTheSame()
    {
        byte[][] documents = [Report(true), Slides(), FromHtml(), Report(false)];

        var pages = Pages(Merge(documents));

        var separate = documents.SelectMany(Pages).ToList();
        await Assert.That(separate.Count).IsGreaterThan(6);
        await Assert.That(pages.Count).IsEqualTo(separate.Count);
        var different = Enumerable
            .Range(0, pages.Count)
            .Where(_ => !pages[_].SequenceEqual(separate[_]))
            .ToList();
        await Assert.That(different).IsEmpty();
    }

    /// <summary>
    /// The comparison has to notice a difference for the test above to mean anything.
    /// </summary>
    [Test]
    public async Task WithTheExistingStylesThePagesDiffer()
    {
        using var document = Word.Document.OpenForAppend(Report(false));
        using (var view = Word.DocumentView.Open(Slides()))
        {
            document.Append(
                view,
                new()
                {
                    Styles = Word.AppendStyles.UseExisting
                });
        }

        var pages = Pages(document.ToArray());

        await Assert.That(pages[^1].SequenceEqual(Pages(Slides())[^1])).IsFalse();
    }
}
