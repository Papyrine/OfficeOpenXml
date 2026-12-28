using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Where blocks go in a body that has its section properties already, which have to stay last.
/// </summary>
/// <remarks>
/// A block goes after the one that was appended before it, without looking through the body for the
/// place. What is remembered for that can be out of date, when the caller has changed the body
/// through its element, and each block still has to end up just before the section properties.
/// </remarks>
public class BlockOrderTests
{
    [Test]
    public async Task BlocksStayInOrderAheadOfTheSection()
    {
        using var document = WDocument.Create();
        document.Body.Paragraph("before");
        _ = document.Body.Section;
        document.Body.Paragraph("a");
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.Paragraph("b");
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddSection();
        document.Body.Paragraph("c");
        document.Body.AddTable(_ => _.Row("cell"));

        DocumentAssert.IsValid(document);
        await Assert.That(Blocks(document)).IsEquivalentTo(
            ["before", "a", "tbl", "b", "tbl", "", "tbl", "break", "c", "tbl", "", "sectPr"],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task ABlockAfterOneThatWasRemoved()
    {
        using var document = WDocument.Create();
        _ = document.Body.Section;
        document.Body.Paragraph("a");
        document.Body.Paragraph("b");
        document.Body.ToOpenXml().Elements<W.Paragraph>().Last().Remove();
        document.Body.Paragraph("c");

        await Assert.That(Blocks(document)).IsEquivalentTo(["a", "c", "sectPr"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ABlockAfterOneThatWasMoved()
    {
        using var document = WDocument.Create();
        _ = document.Body.Section;
        document.Body.Paragraph("a");
        document.Body.Paragraph("b");
        var body = document.Body.ToOpenXml();
        var moved = body.Elements<W.Paragraph>().Last();
        moved.Remove();
        body.PrependChild(moved);
        document.Body.Paragraph("c");

        await Assert.That(Blocks(document)).IsEquivalentTo(["b", "a", "c", "sectPr"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ABlockAfterOneThatWasInsertedInTheElement()
    {
        using var document = WDocument.Create();
        _ = document.Body.Section;
        document.Body.Paragraph("a");
        document.Body.ToOpenXml().LastChild!.InsertBeforeSelf(new W.Paragraph(new W.Run(new W.Text("raw"))));
        document.Body.Paragraph("b");

        await Assert.That(Blocks(document)).IsEquivalentTo(["a", "raw", "b", "sectPr"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AParagraphAfterATableThatWasRemovedStillTakesTheSeparatorsPlace()
    {
        using var document = WDocument.Create();
        _ = document.Body.Section;
        document.Body.Paragraph("a");
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.ToOpenXml().RemoveAllChildren<W.Table>();
        document.Body.Paragraph("b");

        await Assert.That(Blocks(document)).IsEquivalentTo(["a", "b", "sectPr"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task BlocksAddedToAnOpenedDocument()
    {
        using var written = WDocument.Create();
        _ = written.Body.Section;
        written.Body.Paragraph("a");
        written.Body.Paragraph("b");

        using var document = WDocument.OpenForAppend(written.ToArray());
        document.Body.Paragraph("c");
        document.Body.Paragraph("d");

        await Assert.That(Blocks(document)).IsEquivalentTo(["a", "b", "c", "d", "sectPr"], CollectionOrdering.Matching);
    }

    static List<string> Blocks(WDocument document) =>
        document.Body.ToOpenXml().ChildElements.Select(Describe).ToList();

    static string Describe(OpenXmlElement block)
    {
        if (block is not W.Paragraph paragraph)
        {
            return block.LocalName;
        }

        return paragraph.ParagraphProperties?.SectionProperties is null ? paragraph.InnerText : "break";
    }
}
