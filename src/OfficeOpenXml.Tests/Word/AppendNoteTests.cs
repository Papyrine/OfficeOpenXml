using static AppendHelper;
using W = OfficeOpenXml.Wordprocessing;
using W15 = OfficeOpenXml.Office2013.Word;

/// <summary>
/// Footnotes, endnotes and comments stay with the text they are about.
/// </summary>
public class AppendNoteTests
{
    const string a4 = """<w:pgSz w:w="11906" w:h="16838"/>""";
    const string afterSections = """<w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr>""";

    static string Note(string kind, string text, int id, string properties = "") =>
        $"""<w:p>{(properties == "" ? "" : $"<w:pPr>{properties}</w:pPr>")}<w:r><w:t>{text}</w:t></w:r><w:r><w:{kind}Reference w:id="{id}"/></w:r></w:p>""";

    static string Notes(string kind, params (int Id, string Text)[] notes) =>
        $"""
         <w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>
         <w:{kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>
         """ +
        string.Concat(notes.Select(_ => $"""<w:{kind} w:id="{_.Id}">{Text(_.Text)}</w:{kind}>"""));

    static byte[] WithFootnotes(string body, params (int Id, string Text)[] notes) =>
        Create(
            body,
            parts: _ => _.AddNewPart<FootnotesPart>().Footnotes = new(Root("w:footnotes", Notes("footnote", notes))));

    static byte[] WithEndnotes(string body, string? settings, params (int Id, string Text)[] notes) =>
        Create(
            body,
            settings: settings,
            parts: _ => _.AddNewPart<EndnotesPart>().Endnotes = new(Root("w:endnotes", Notes("endnote", notes))));

    static List<string> FootnotesInOrder(MergedDocument merged)
    {
        var notes = merged.Main.FootnotesPart!.Footnotes!.Elements<W.Footnote>().ToList();
        return
        [
            .. merged.Body
                .Descendants<W.FootnoteReference>()
                .Select(reference => notes.Single(_ => _.Id!.Value == reference.Id!.Value).InnerText)
        ];
    }

    [Test]
    public async Task FootnotesKeepTheirText()
    {
        using var merged = Append(
            WithFootnotes(Note("footnote", "Existing", 1), (1, "Existing note")),
            // The notes are in another order than the text, and one isn't used.
            WithFootnotes(
                Note("footnote", "First", 5) + Note("footnote", "Second", 1),
                (1, "Second note"),
                (2, "Unused note"),
                (5, "First note")));

        await Assert.That(FootnotesInOrder(merged)).IsEquivalentTo(
            ["Existing note", "First note", "Second note"],
            CollectionOrdering.Matching);
        // The two lines above the notes are notes too.
        await Assert.That(merged.Main.FootnotesPart!.Footnotes!.Elements<W.Footnote>().Count()).IsEqualTo(5);
    }

    [Test]
    public async Task TheFirstFootnotesBringTheLineAboveThem()
    {
        var source = Create(
            Note("footnote", "Added", 1),
            settings: """<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>""",
            parts: main => main.AddNewPart<FootnotesPart>().Footnotes = new(
                Root("w:footnotes", Notes("footnote", (1, "Added note")).Replace("<w:separator/>", "<w:t>Notes:</w:t>"))));

        using var merged = Append(Create(Text("Existing")), source);

        var notes = merged.Main.FootnotesPart!.Footnotes!.Elements<W.Footnote>().ToList();
        var separator = notes.Single(_ => _.Type?.Value == W.FootnoteEndnoteValues.Separator);
        await Assert.That(separator.InnerText).IsEqualTo("Notes:");
        // Word only looks at the ones that the settings name.
        await Assert.That(merged.Settings.GetFirstChild<W.FootnoteDocumentWideProperties>()!.Elements<W.FootnoteSpecialReference>().Select(_ => _.Id!.Value))
            .Contains(separator.Id!.Value);
        await Assert.That(FootnotesInOrder(merged)).IsEquivalentTo(["Added note"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AFootnoteCanBeAddedAfterwards()
    {
        using var document = WDocument.Create();
        document.Body.AddParagraph("Existing").AddFootnote(document, _ => _.AddParagraph("Existing note"));
        using (var view = WDocumentView.Open(WithFootnotes(Note("footnote", "Added", 1), (1, "Added note"))))
        {
            document.Append(view);
        }

        document.Body.AddParagraph("After").AddFootnote(document, _ => _.AddParagraph("Note after"));

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(FootnotesInOrder(merged).Select(_ => _.Trim())).IsEquivalentTo(
            ["Existing note", "Added note", "Note after"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// Word puts endnotes at the end of the whole document, unless it is set to have them after the
    /// sections.
    /// </summary>
    [Test]
    public async Task EndnotesStayAtTheEndOfTheirDocument()
    {
        using var merged = Append(
            WithEndnotes(
                Note("endnote", "Existing", 1, $"<w:sectPr>{a4}</w:sectPr>") + Text("End") + $"<w:sectPr>{a4}</w:sectPr>",
                null,
                (1, "Existing note")),
            WithEndnotes(
                Note("endnote", "Added", 1, $"<w:sectPr>{a4}</w:sectPr>") + Text("Last") + $"<w:sectPr>{a4}</w:sectPr>",
                null,
                (1, "Added note")));

        await Assert.That(merged.Settings.GetFirstChild<W.EndnoteDocumentWideProperties>()!.GetFirstChild<W.EndnotePosition>()!.Val!.Value)
            .IsEqualTo(W.EndnotePositionValues.SectionEnd);
        // A section with this leaves its notes to the one after it.
        await Assert.That(merged.Sections.Select(_ => _.GetFirstChild<W.NoEndnote>() != null)).IsEquivalentTo(
            [true, false, true, false],
            CollectionOrdering.Matching);
        await Assert.That(merged.Main.EndnotesPart!.Endnotes!.Elements<W.Endnote>().Select(_ => _.InnerText)).IsEquivalentTo(
            ["", "", "Existing note", "Added note"],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task EndnotesAfterEachSectionStayThere()
    {
        using var merged = Append(
            Create(Text("Existing") + $"<w:sectPr>{a4}</w:sectPr>"),
            WithEndnotes(
                Note("endnote", "First", 1, $"<w:sectPr>{a4}</w:sectPr>") + Note("endnote", "Second", 2) + $"<w:sectPr>{a4}</w:sectPr>",
                afterSections,
                (1, "First note"),
                (2, "Second note")));

        await Assert.That(merged.Settings.GetFirstChild<W.EndnoteDocumentWideProperties>()!.GetFirstChild<W.EndnotePosition>()!.Val!.Value)
            .IsEqualTo(W.EndnotePositionValues.SectionEnd);
        await Assert.That(merged.Sections.Skip(1).Select(_ => _.GetFirstChild<W.NoEndnote>())).IsEquivalentTo(
            [null, (W.NoEndnote?) null],
            CollectionOrdering.Matching);
    }

    const string commented =
        """
        <w:p>
          <w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/><w:r><w:t>{0}</w:t></w:r><w:commentRangeEnd w:id="1"/>
          <w:r><w:commentReference w:id="1"/></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>
        </w:p>
        """;

    static byte[] WithComments(string text, string author) =>
        Create(
            commented.Replace("{0}", text),
            parts: main =>
            {
                main.AddNewPart<WordprocessingCommentsPart>().Comments = new(
                    Root(
                        "w:comments",
                        $"""
                         <w:comment w:id="1" w:author="{author}"><w:p w14:paraId="00000001"><w:r><w:t>{text} comment</w:t></w:r></w:p></w:comment>
                         <w:comment w:id="2" w:author="{author}"><w:p w14:paraId="00000002"><w:r><w:t>{text} reply</w:t></w:r></w:p></w:comment>
                         <w:comment w:id="3" w:author="Nobody"><w:p w14:paraId="00000003"><w:r><w:t>Unused</w:t></w:r></w:p></w:comment>
                         """));
                main.AddNewPart<WordprocessingCommentsExPart>().CommentsEx = new(
                    Root(
                        "w15:commentsEx",
                        """
                        <w15:commentEx w15:paraId="00000001" w15:done="1"/>
                        <w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/>
                        """));
                main.AddNewPart<WordprocessingPeoplePart>().People = new(
                    Root(
                        "w15:people",
                        $"""
                         <w15:person w15:author="{author}"><w15:presenceInfo w15:providerId="None" w15:userId="{author}"/></w15:person>
                         <w15:person w15:author="Nobody"><w15:presenceInfo w15:providerId="None" w15:userId="Nobody"/></w15:person>
                         """));
            });

    [Test]
    public async Task CommentsKeepTheirRepliesAndAuthors()
    {
        using var merged = Append(WithComments("Existing", "Alex"), WithComments("Added", "Sam"));

        var comments = merged.Main.WordprocessingCommentsPart!.Comments!.Elements<W.Comment>().ToList();
        var references = merged.Body.Descendants<W.CommentReference>().Select(_ => _.Id!.Value).ToList();
        await Assert.That(references.Select(id => comments.Single(_ => _.Id!.Value == id).InnerText)).IsEquivalentTo(
            ["Existing comment", "Existing reply", "Added comment", "Added reply"],
            CollectionOrdering.Matching);
        await Assert.That(merged.Body.Descendants<W.CommentRangeStart>().Select(_ => _.Id!.Value)).IsEquivalentTo(
            references,
            CollectionOrdering.Matching);

        // Which comment a reply belongs to, and whether it was resolved, goes by the id of a paragraph.
        var threads = merged.Main.WordprocessingCommentsExPart!.CommentsEx!.Elements<W15.CommentEx>().ToList();
        await Assert.That(threads.Count).IsEqualTo(4);
        string ParagraphOf(string text) =>
            comments.Single(_ => _.InnerText == text).GetFirstChild<W.Paragraph>()!.ParagraphId!.Value!;
        await Assert.That(threads[2].ParaId!.Value).IsEqualTo(ParagraphOf("Added comment"));
        await Assert.That(threads[2].Done!.Value).IsTrue();
        await Assert.That(threads[3].ParaId!.Value).IsEqualTo(ParagraphOf("Added reply"));
        await Assert.That(threads[3].ParaIdParent!.Value).IsEqualTo(ParagraphOf("Added comment"));
        await Assert.That(threads.Select(_ => _.ParaId!.Value).Distinct().Count()).IsEqualTo(4);

        await Assert.That(merged.Main.WordprocessingPeoplePart!.People!.Elements<W15.Person>().Select(_ => _.Author!.Value!))
            .IsEquivalentTo(["Alex", "Nobody", "Sam"], CollectionOrdering.Matching);
    }

    /// <summary>
    /// Word takes a document where two marks name one comment for corrupt, but opens one where two
    /// comments have the same id.
    /// </summary>
    [Test]
    public async Task CommentsWithTheSameIdAreToldApart()
    {
        const string mark = """<w:p><w:r><w:t>{0}</w:t></w:r><w:r><w:commentReference w:id="0"/></w:r></w:p>""";
        var source = Create(
            mark.Replace("{0}", "One") + mark.Replace("{0}", "Two"),
            parts: _ => _.AddNewPart<WordprocessingCommentsPart>().Comments = new(
                Root(
                    "w:comments",
                    $"""
                     <w:comment w:id="0" w:author="Sam">{Text("First")}</w:comment>
                     <w:comment w:id="0" w:author="Sam">{Text("Second")}</w:comment>
                     """)));

        using var merged = Append(Create(Text("Existing")), source);

        var comments = merged.Main.WordprocessingCommentsPart!.Comments!.Elements<W.Comment>().ToList();
        var references = merged.Body.Descendants<W.CommentReference>().ToList();
        await Assert.That(references.Select(reference => comments.Single(_ => _.Id!.Value == reference.Id!.Value).InnerText))
            .IsEquivalentTo(["First", "Second"], CollectionOrdering.Matching);
    }
}
