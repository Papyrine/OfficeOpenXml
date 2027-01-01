using static AppendHelper;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// The lists of an appended document start where they did, and don't continue existing ones.
/// </summary>
public class AppendListTests
{
    static string Definition(int id, string nsid, string level = "", string levelStyle = "") =>
        $"""
         <w:abstractNum w:abstractNumId="{id}">
           <w:nsid w:val="{nsid}"/><w:multiLevelType w:val="multilevel"/>
           <w:lvl w:ilvl="0">
             <w:start w:val="1"/><w:numFmt w:val="decimal"/>{levelStyle}<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>
             <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>{level}
           </w:lvl>
         </w:abstractNum>
         """;

    static string Instance(int id, int definition, string content = "") =>
        $"""<w:num w:numId="{id}"><w:abstractNumId w:val="{definition}"/>{content}</w:num>""";

    static string Item(string text, int list, string more = "") =>
        Text(text, $"""<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{list}"/></w:numPr>{more}""");

    static int? ListOf(MergedDocument merged, string text) =>
        merged.Paragraph(text).ParagraphProperties?.NumberingProperties?.NumberingId?.Val?.Value;

    static List<int> ListsIn(MergedDocument merged) =>
        [.. merged.Body.Descendants<W.NumberingId>().Select(_ => _.Val!.Value)];

    static W.AbstractNum DefinitionOf(MergedDocument merged, int? list)
    {
        var numbering = merged.Main.NumberingDefinitionsPart!.Numbering!;
        var instance = numbering.Elements<W.NumberingInstance>().Single(_ => _.NumberID!.Value == list);
        return numbering.Elements<W.AbstractNum>().Single(_ => _.AbstractNumberId!.Value == instance.AbstractNumId!.Val!.Value);
    }

    /// <summary>
    /// Word takes lists with the same definition, or with the same number in it, for one list.
    /// </summary>
    [Test]
    public async Task AListStartsAgain()
    {
        var source = Create(
            Item("One", 1) + Item("Two", 1),
            numbering: Definition(0, "1A2B3C4D") + Instance(1, 0));

        using var merged = Append(source, source.ToArray());

        await Assert.That(ListsIn(merged)).IsEquivalentTo([1, 1, 2, 2], CollectionOrdering.Matching);
        var first = DefinitionOf(merged, 1);
        var second = DefinitionOf(merged, 2);
        await Assert.That(second).IsNotSameReferenceAs(first);
        await Assert.That(second.Nsid!.Val!.Value).IsNotEqualTo(first.Nsid!.Val!.Value);
        await Assert.That(second.Elements<W.Level>().Single().OuterXml).IsEqualTo(first.Elements<W.Level>().Single().OuterXml);
    }

    /// <summary>
    /// Two lists that share a definition are one list that goes on, unless one states its start.
    /// </summary>
    [Test]
    public async Task ListsThatBelongTogetherStayTogether()
    {
        const string restart = """<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>""";
        var source = Create(
            Item("One", 4) + Item("Two", 9),
            numbering: Definition(7, "1A2B3C4D") + Instance(4, 7) + Instance(9, 7, restart));

        using var merged = Append(Create(Text("Existing")), source);

        await Assert.That(DefinitionOf(merged, ListOf(merged, "Two"))).IsSameReferenceAs(DefinitionOf(merged, ListOf(merged, "One")));
        var instance = merged.Main.NumberingDefinitionsPart!.Numbering!
            .Elements<W.NumberingInstance>()
            .Single(_ => _.NumberID!.Value == ListOf(merged, "Two"));
        await Assert.That(instance.GetFirstChild<W.LevelOverride>()!.StartOverrideNumberingValue!.Val!.Value).IsEqualTo(5);
    }

    [Test]
    public async Task OnlyListsThatAreUsedAreAdded()
    {
        var source = Create(
            Item("One", 2),
            numbering: Definition(0, "1A2B3C4D") + Definition(1, "2A2B3C4D") + Instance(1, 0) + Instance(2, 1));

        using var merged = Append(Create(Text("Existing")), source);

        var numbering = merged.Main.NumberingDefinitionsPart!.Numbering!;
        await Assert.That(numbering.Elements<W.AbstractNum>().Count()).IsEqualTo(1);
        await Assert.That(numbering.Elements<W.NumberingInstance>().Count()).IsEqualTo(1);
    }

    /// <summary>
    /// Zero is how a paragraph leaves the list of its style.
    /// </summary>
    [Test]
    public async Task NoListStaysNoList()
    {
        var existing = Create(Item("Existing", 1), numbering: Definition(0, "1A2B3C4D") + Instance(1, 0));

        // The existing document has a list with the number that isn't defined in the other.
        using var merged = Append(existing, Create(Item("None", 0) + Item("Undefined", 1)));

        await Assert.That(ListOf(merged, "None")).IsEqualTo(0);
        await Assert.That(ListOf(merged, "Undefined")).IsEqualTo(0);
    }

    const string headings =
        """
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
        <w:style w:type="paragraph" w:styleId="Heading1">
          <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
          <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="432" w:hanging="432"/></w:pPr>
        </w:style>
        """;

    static byte[] NumberedHeadings(string text) =>
        Create(
            Text(text, """<w:pStyle w:val="Heading1"/>"""),
            headings,
            Definition(0, "1A2B3C4D", levelStyle: """<w:pStyle w:val="Heading1"/>""") + Instance(1, 0));

    /// <summary>
    /// Documents with one template share the style, and with it the list. So the list is on the
    /// paragraphs, and with that it needs the indent of the style.
    /// </summary>
    [Test]
    public async Task NumberedHeadingsStartAgainWithoutAnotherStyle()
    {
        using var merged = Append(NumberedHeadings("Existing"), NumberedHeadings("Added"));

        await Assert.That(merged.StyleOf("Added")!.StyleId!.Value).IsEqualTo("Heading1");
        await Assert.That(merged.Styles.Count).IsEqualTo(2);
        await Assert.That(ListOf(merged, "Existing")).IsNull();
        var properties = merged.Paragraph("Added").ParagraphProperties!;
        await Assert.That(ListOf(merged, "Added")).IsEqualTo(2);
        await Assert.That(properties.Indentation!.Left!.Value).IsEqualTo("432");
        await Assert.That(properties.Indentation.Hanging!.Value).IsEqualTo("432");
        // A style belongs to one list.
        await Assert.That(DefinitionOf(merged, 2).Descendants<W.ParagraphStyleIdInLevel>()).IsEmpty();
    }

    [Test]
    public async Task AnAddedStyleKeepsItsList()
    {
        using var merged = Append(Create(Text("Existing")), NumberedHeadings("Added"));

        var style = merged.StyleOf("Added")!;
        var list = style.StyleParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value;
        await Assert.That(ListOf(merged, "Added")).IsNull();
        await Assert.That(DefinitionOf(merged, list).Descendants<W.ParagraphStyleIdInLevel>().Single().Val!.Value)
            .IsEqualTo(style.StyleId!.Value);
    }

    /// <summary>
    /// A third document finds the style of the first, and still starts again.
    /// </summary>
    [Test]
    public async Task NumberedHeadingsStartAgainInEachDocument()
    {
        using var document = WDocument.OpenForAppend(NumberedHeadings("Existing"));
        foreach (var text in (string[]) ["Second", "Third"])
        {
            using var view = WDocumentView.Open(NumberedHeadings(text));
            document.Append(view);
        }

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(ListOf(merged, "Second")).IsEqualTo(2);
        await Assert.That(ListOf(merged, "Third")).IsEqualTo(3);
        await Assert.That(merged.Styles.Count).IsEqualTo(2);
    }

    [Test]
    public async Task WithTheExistingStylesAListStillStartsAgain()
    {
        var source = Create(Item("One", 1), numbering: Definition(0, "1A2B3C4D") + Instance(1, 0));

        using var merged = Append(
            source,
            source.ToArray(),
            new()
            {
                Styles = WAppendStyles.UseExisting
            });

        await Assert.That(ListsIn(merged)).IsEquivalentTo([1, 2], CollectionOrdering.Matching);
    }

    [Test]
    public async Task APictureForABulletComesAlong()
    {
        const string picture =
            """
            <w:numPicBullet w:numPicBulletId="0">
              <w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="bullet" style="width:9pt;height:9pt"><v:imagedata r:id="picture"/></v:shape></w:pict>
            </w:numPicBullet>
            """;
        static void AddPicture(MainDocumentPart main, byte size)
        {
            using var stream = new MemoryStream(SamplePng.Create(size, size));
            main.NumberingDefinitionsPart!.AddImagePart(ImagePartType.Png, "picture").FeedData(stream);
        }

        static byte[] Document(byte size) =>
            Create(
                Item($"Item {size}", 1),
                numbering: picture + Definition(0, "1A2B3C4D").Replace("""<w:lvlJc""", """<w:lvlPicBulletId w:val="0"/><w:lvlJc""") + Instance(1, 0),
                parts: _ => AddPicture(_, size));

        using var merged = Append(Document(3), Document(4));

        var part = merged.Main.NumberingDefinitionsPart!;
        var bullets = part.Numbering!.Elements<W.NumberingPictureBullet>().ToList();
        await Assert.That(bullets.Select(_ => _.NumberingPictureBulletId!.Value)).IsEquivalentTo([0, 1], CollectionOrdering.Matching);
        await Assert.That(DefinitionOf(merged, ListOf(merged, "Item 4")).Descendants<W.LevelPictureBulletId>().Single().Val!.Value).IsEqualTo(1);
        var ids = bullets
            .Select(_ => _.Descendants<OfficeOpenXml.Vml.ImageData>().Single().RelationshipId!.Value!)
            .ToList();
        using var stream = part.GetPartById(ids[1]).GetStream();
        using var content = new MemoryStream();
        await stream.CopyToAsync(content);
        await Assert.That(content.ToArray()).IsEquivalentTo(SamplePng.Create(4, 4), CollectionOrdering.Matching);
        await Assert.That(ids[0]).IsNotEqualTo(ids[1]);
    }

    /// <summary>
    /// A list added afterwards gets a number that is free, and its definition is before the lists.
    /// </summary>
    [Test]
    public async Task AListCanBeAddedAfterwards()
    {
        var source = Create(Item("One", 1), numbering: Definition(0, "1A2B3C4D") + Instance(1, 0));
        using var document = WDocument.Create();
        var before = document.Numbering.AddNumbered();
        document.Body.AddParagraph("Before").Formatting(_ => _.List = before.At());
        using (var view = WDocumentView.Open(source))
        {
            document.Append(view);
        }

        var after = document.Numbering.AddNumbered();
        document.Body.AddParagraph("After").Formatting(_ => _.List = after.At());

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        var lists = ListsIn(merged);
        await Assert.That(lists.Distinct().Count()).IsEqualTo(3);
        foreach (var list in lists)
        {
            await Assert.That(DefinitionOf(merged, list)).IsNotNull();
        }
    }
}
