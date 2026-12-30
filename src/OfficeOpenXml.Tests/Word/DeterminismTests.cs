
public class DeterminismTests
{
    [Test]
    public async Task TheSameContentProducesTheSamePartXml()
    {
        var first = BuildParts();
        var second = BuildParts();

        // What this library controls, and all of it: the same calls produce byte-identical part
        // XML. Relationship ids are pinned rather than generated, and nothing in the emitters
        // depends on iteration order or on the clock.
        await Assert.That(second).IsEqualTo(first);
    }

    [Test]
    public async Task ThePackageItselfIsByteIdentical()
    {
        var first = Build();
        // The entries of a zip file have a time, in steps of two seconds
        await Task.Delay(2100);
        var second = Build();

        // A consumer that paginates documents itself and writes page numbers in compares two runs
        // byte for byte, so the package around the parts has to agree as well.
        await Assert.That(second).IsEquivalentTo(first, CollectionOrdering.Matching);
    }

    [Test]
    public async Task RelationshipIdsArePinnedRatherThanGenerated()
    {
        using var document = WDocument.Create();
        document.Styles.EnsureBuiltIn(WBuiltInStyle.Normal);
        document.Numbering.AddBullet();
        document.Body.AddParagraph().AddImage(document, SamplePng.Create(8, 8));

        using var stream = new MemoryStream(document.ToArray());
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;

        await Assert.That(main.GetIdOfPart(main.StyleDefinitionsPart!)).IsEqualTo("rStyles");
        await Assert.That(main.GetIdOfPart(main.DocumentSettingsPart!)).IsEqualTo("rSettings");
        await Assert.That(main.GetIdOfPart(main.NumberingDefinitionsPart!)).IsEqualTo("rNumbering");
        await Assert.That(main.GetIdOfPart(main.ImageParts.Single())).IsEqualTo("rImage1");
    }

    static string BuildParts()
    {
        using var stream = new MemoryStream(Build());
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        return string.Join(
            '\n',
            main.Document!.OuterXml,
            main.StyleDefinitionsPart?.Styles?.OuterXml ?? "",
            main.DocumentSettingsPart?.Settings?.OuterXml ?? "",
            main.NumberingDefinitionsPart?.Numbering?.OuterXml ?? "");
    }

    static byte[] Build()
    {
        using var document = WDocument.Create();
        // Fixed rather than "now", because the created and modified timestamps are otherwise the
        // moment of generation and no two runs can agree.
        document.Properties.Created = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        document.Properties.Modified = document.Properties.Created;
        document.Properties.Title = "Determinism";

        document.Styles.EnsureBuiltIn(WBuiltInStyle.TableGrid);
        document.Body.Paragraph("Heading", "Heading1");
        document.Body.AddParagraph().AddLink(document, "https://example.org", "link");
        document.Body.Section.AddHeader().AddParagraph().AddLink(document, "https://example.org/header", "link");
        document.Body.Section.AddFooter().AddParagraph("footer");
        document.Body.AddTable(
            _ => _
                .Style("TableGrid")
                .Width(WWidth.Percent(100))
                .HeaderRow("Name", "Value")
                .Row("a", "1"));
        return document.ToArray();
    }
}
