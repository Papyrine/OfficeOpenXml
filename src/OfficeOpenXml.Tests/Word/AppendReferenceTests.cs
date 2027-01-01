using static AppendHelper;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Names and ids that are taken get another one, and what refers to them follows.
/// </summary>
public class AppendReferenceTests
{
    static string Bookmarked(string text, string name, int id = 0) =>
        $"""<w:p><w:bookmarkStart w:id="{id}" w:name="{name}"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id="{id}"/></w:p>""";

    // Word splits an instruction wherever it likes.
    static string Field(params string[] instruction) =>
        $"""
         <w:p>
           <w:r><w:fldChar w:fldCharType="begin"/></w:r>
           {string.Concat(instruction.Select(_ => $"""<w:r><w:instrText xml:space="preserve">{_}</w:instrText></w:r>"""))}
           <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Result</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
         </w:p>
         """;

    static string Instruction(W.Paragraph paragraph) =>
        string.Concat(paragraph.Descendants<W.FieldCode>().Select(_ => _.Text));

    [Test]
    public async Task ABookmarkThatIsTakenGetsAnotherName()
    {
        var source = Create(
            Bookmarked("Added", "_Ref1") +
            """<w:p><w:hyperlink w:anchor="_Ref1"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p>""" +
            """<w:p><w:fldSimple w:instr=" PAGEREF _Ref1 \h "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>""" +
            Field(" REF ", "_Re", "f1 \\h "));

        using var merged = Append(Create(Bookmarked("Existing", "_Ref1")), source);

        var bookmarks = merged.Body.Descendants<W.BookmarkStart>().ToList();
        await Assert.That(bookmarks.Select(_ => _.Name!.Value!)).IsEquivalentTo(["_Ref1", "_Ref1_2"], CollectionOrdering.Matching);
        await Assert.That(bookmarks[0].Id!.Value).IsNotEqualTo(bookmarks[1].Id!.Value);
        await Assert.That(merged.Body.Descendants<W.BookmarkEnd>().Last().Id!.Value).IsEqualTo(bookmarks[1].Id!.Value);
        await Assert.That(merged.Body.Descendants<W.Hyperlink>().Single().Anchor!.Value).IsEqualTo("_Ref1_2");
        await Assert.That(merged.Body.Descendants<W.SimpleField>().Single().Instruction!.Value).IsEqualTo(" PAGEREF _Ref1_2 \\h ");
        await Assert.That(Instruction(merged.Paragraphs[^1])).IsEqualTo(" REF _Ref1_2 \\h ");
    }

    [Test]
    public async Task ABookmarkThatIsFreeKeepsItsName()
    {
        using var merged = Append(
            Create(Bookmarked("Existing", "One")),
            Create(Bookmarked("Added", "Two") + Field(" REF Two ")));

        await Assert.That(merged.Body.Descendants<W.BookmarkStart>().Last().Name!.Value).IsEqualTo("Two");
        await Assert.That(Instruction(merged.Paragraphs[^1])).IsEqualTo(" REF Two ");
    }

    /// <summary>
    /// Word shortens longer names, which would make them the same again.
    /// </summary>
    [Test]
    public async Task ALongBookmarkStaysWithinTheLimit()
    {
        var name = new string('a', 40);

        using var merged = Append(Create(Bookmarked("Existing", name)), Create(Bookmarked("Added", name)));

        await Assert.That(merged.Body.Descendants<W.BookmarkStart>().Last().Name!.Value).IsEqualTo(new string('a', 38) + "_2");
    }

    /// <summary>
    /// A new bookmark must not get the id of one in a header.
    /// </summary>
    [Test]
    public async Task IdsInHeadersCount()
    {
        var existing = Create(
            Text("Existing") + """<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr>""",
            parts: _ => _.AddNewPart<HeaderPart>("header").Header = new(Root("w:hdr", Bookmarked("Header", "InHeader", 7))));

        using var merged = Append(existing, Create(Bookmarked("Added", "InBody", 7)));

        await Assert.That(merged.Body.Descendants<W.BookmarkStart>().Single().Id!.Value).IsNotEqualTo("7");
    }

    const string styles =
        """
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="{0}"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="{0}"/></w:rPr></w:style>
        """;

    static string Styled(string text, string id) =>
        Text(text, $"""<w:pStyle w:val="{id}"/>""");

    [Test]
    [Arguments(" STYLEREF \"heading 1\" \\n ", " STYLEREF \"heading 1 (2)\" \\n ")]
    [Arguments(" STYLEREF 1 ", " STYLEREF \"heading 1 (2)\" ")]
    [Arguments(" STYLEREF Chapter ", " STYLEREF \"Chapter (2)\" ")]
    [Arguments(" TOC \\o \"1-3\" \\t \"Chapter,1,Other,2\" ", " TOC \\o \"1-3\" \\t \"Chapter (2),1,Other,2\" ")]
    [Arguments(" TOC \\b _Ref1 \\h ", " TOC \\b _Ref1_2 \\h ")]
    [Arguments(" SEQ Figure _Ref1 ", " SEQ Figure _Ref1_2 ")]
    [Arguments(" HYPERLINK \\l \"_Ref1\" ", " HYPERLINK \\l \"_Ref1_2\" ")]
    [Arguments(" HYPERLINK \"https://example.com/_Ref1\" ", " HYPERLINK \"https://example.com/_Ref1\" ")]
    [Arguments(" DATE ", " DATE ")]
    public async Task FieldsFollowNewNames(string instruction, string expected)
    {
        static string Body(string text) =>
            Styled(text, "Heading1") + Styled(text + " chapter", "Chapter") + Bookmarked(text + " bookmark", "_Ref1");

        using var merged = Append(
            Create(Body("Existing"), styles.Replace("{0}", "FF0000")),
            Create(Body("Added") + Field(instruction), styles.Replace("{0}", "0000FF")));

        await Assert.That(Instruction(merged.Paragraphs[^1])).IsEqualTo(expected);
    }

    [Test]
    public async Task AFieldInsideAnotherIsFollowedToo()
    {
        const string nested =
            """
            <w:p>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF _Ref1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
              <w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:p>
            """;

        using var merged = Append(Create(Bookmarked("Existing", "_Ref1")), Create(Bookmarked("Added", "_Ref1") + nested));

        await Assert.That(Instruction(merged.Paragraphs[^1])).IsEqualTo(" IF  REF _Ref1_2  = 1 \"a\" \"b\" ");
    }

    [Test]
    public async Task IdsOfDrawingsControlsAndParagraphsAreUnique()
    {
        const string body =
            """
            <w:p w14:paraId="12345678"><w:r><w:drawing><wp:inline>
              <wp:extent cx="1000" cy="1000"/><wp:docPr id="1" name="Shape"/>
              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr/><wps:bodyPr/></wps:wsp>
              </a:graphicData></a:graphic>
            </wp:inline></w:drawing></w:r></w:p>
            <w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p w14:paraId="12345679"/></w:sdtContent></w:sdt>
            <w:p><w:ins w:id="3" w:author="Sam"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p>
            """;

        using var merged = Append(Create(body), Create(body));

        await Assert.That(merged.Body.Descendants<DW.DocProperties>().Select(_ => _.Id!.Value)).HasDistinctItems();
        await Assert.That(merged.Body.Descendants<W.SdtId>().Select(_ => _.Val!.Value)).HasDistinctItems();
        await Assert.That(merged.Body.Descendants<W.InsertedRun>().Select(_ => _.Id!.Value)).HasDistinctItems();
        await Assert.That(merged.Body.Descendants<W.Paragraph>().Select(_ => _.ParagraphId?.Value).OfType<string>()).HasDistinctItems();
    }

    /// <summary>
    /// The data is in a part that stays behind, and the existing document can have one with the same
    /// id. Word would show that in place of the text.
    /// </summary>
    [Test]
    public async Task AContentControlKeepsItsTextAndNotItsData()
    {
        const string control =
            """
            <w:p><w:sdt>
              <w:sdtPr><w:alias w:val="Title"/><w:dataBinding w:xpath="/title" w:storeItemID="{11111111-1111-1111-1111-111111111111}"/><w:text/></w:sdtPr>
              <w:sdtContent><w:r><w:t>The title</w:t></w:r></w:sdtContent>
            </w:sdt></w:p>
            """;

        using var merged = Append(Create(Text("Existing")), Create(control));

        await Assert.That(merged.Body.Descendants<W.DataBinding>()).IsEmpty();
        await Assert.That(merged.Body.Descendants<W.SdtAlias>().Single().Val!.Value).IsEqualTo("Title");
        await Assert.That(merged.Paragraph("The title")).IsNotNull();
    }

    /// <summary>
    /// Word takes a document for corrupt when a prefix that is in a text isn't declared.
    /// </summary>
    [Test]
    public async Task PrefixesInTextsAreDeclared()
    {
        const string alternatives =
            """
            <w:p><w:r><mc:AlternateContent>
              <mc:Choice Requires="wps"><w:t>Choice</w:t></mc:Choice>
              <mc:Fallback><w:t>Fallback</w:t></mc:Fallback>
            </mc:AlternateContent></w:r></w:p>
            """;
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            package.AddMainDocumentPart().Document = new(
                Root("w:document", $"<w:body>{alternatives}</w:body>")
                    .Replace("mc:Ignorable=\"w14 w15\"", "mc:Ignorable=\"w14 wx\" xmlns:wx=\"urn:test\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\""));
        }

        using var document = WDocument.Create();
        document.Body.Paragraph("Existing");
        using (var view = WDocumentView.Open(stream.ToArray()))
        {
            document.Append(view);
        }

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        var root = merged.Main.Document!;
        var declared = root.NamespaceDeclarations.ToDictionary(_ => _.Key, _ => _.Value);
        await Assert.That(declared["wps"]).IsEqualTo("http://schemas.microsoft.com/office/word/2010/wordprocessingShape");
        foreach (var prefix in root.MCAttributes!.Ignorable!.Value!.Split(' '))
        {
            await Assert.That(declared).ContainsKey(prefix);
        }
    }
}
