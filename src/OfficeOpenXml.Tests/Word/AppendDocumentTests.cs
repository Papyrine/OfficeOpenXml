using static AppendHelper;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Appending leaves the source as it is, takes one from anywhere, and gives the same file each time.
/// </summary>
public class AppendDocumentTests
{
    static byte[] Rich()
    {
        using var document = WDocument.Create();
        document.Styles.EnsureBuiltIn(WBuiltInStyle.Heading1);
        document.Body.Section.AddHeader().Paragraph("Header");
        document.Body.Paragraph("Heading", "Heading1");
        document.Builder.ListItem(document.Numbering.AddNumbered()).Writeln("Item").EndList();
        document.Body.AddParagraph("Note")
            .AddBookmark(document, "Here", _ => _.Append("bookmark"))
            .AddFootnote(document, _ => _.AddParagraph("The note"));
        document.Body.AddParagraph().AddImage(document, SamplePng.Create(4, 4));
        document.Body.AddParagraph().AddLink(document, "https://example.com", "Link");
        document.Body.AddTable(_ => _.Row("One", "Two"));
        return document.ToArray();
    }

    [Test]
    public async Task NullIsRefused()
    {
        using var document = WDocument.Create();

        await Assert.That(() => document.Append(null!)).Throws<ArgumentNullException>();
    }

    [Test]
    public async Task TheSourceIsOnlyRead()
    {
        var bytes = Rich();
        using var source = new MemoryStream();
        await source.WriteAsync(bytes);
        source.Position = 0;

        using (var view = WDocumentView.Open(source))
        {
            var before = view.MainPart.Document!.OuterXml;
            using var document = WDocument.OpenForAppend(Rich());
            document.Append(view);
            document.Append(view);
            await Assert.That(view.MainPart.Document.OuterXml).IsEqualTo(before);
        }

        await Assert.That(source.ToArray()).IsEquivalentTo(bytes, CollectionOrdering.Matching);
    }

    [Test]
    public async Task TheSameDocumentsGiveTheSameFile()
    {
        static byte[] Merge(byte[] existing, byte[] source)
        {
            using var document = WDocument.OpenForAppend(existing);
            for (var i = 0; i < 2; i++)
            {
                using var view = WDocumentView.Open(source);
                document.Append(view);
            }

            return DocumentAssert.IsValid(document);
        }

        var source = Rich();
        var first = Merge(source, source);
        // The entries of a zip file have a time, in steps of two seconds
        await Task.Delay(2100);

        await Assert.That(Merge(source, source)).IsEquivalentTo(first, CollectionOrdering.Matching);
    }

    [Test]
    public async Task ADocumentThatIsBeingBuiltCanBeAppended()
    {
        using var source = WDocument.Create();
        source.Body.Section.PageSetup.SetA4(WPageOrientation.Landscape);
        var paragraph = source.Body.AddParagraph("Added");
        using var document = WDocument.OpenForAppend(Create(Text("Existing")));
        // Formatting is only written when the document is flushed.
        paragraph.Alignment(WParagraphAlignment.Right);

        document.Append(WDocumentView.Of(source));
        source.Body.Paragraph("Later");

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Paragraph("Added").ParagraphProperties!.Justification!.Val!.Value).IsEqualTo(W.JustificationValues.Right);
        await Assert.That(merged.Sections[^1].GetFirstChild<W.PageSize>()!.Orient!.Value).IsEqualTo(W.PageOrientationValues.Landscape);
        await Assert.That(merged.Body.InnerText).DoesNotContain("Later");
    }

    [Test]
    public async Task ADocumentCanBeAppendedToItself()
    {
        using var document = WDocument.OpenForAppend(Rich());
        document.Body.Paragraph("Pending");

        document.Append(WDocumentView.Of(document));

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Paragraphs.Select(_ => _.InnerText).Count(_ => _ == "Pending")).IsEqualTo(2);
        await Assert.That(merged.Body.Descendants<W.FootnoteReference>().Count()).IsEqualTo(2);
    }

    /// <summary>
    /// The elements of a strict document are in other namespaces.
    /// </summary>
    [Test]
    public async Task AStrictDocumentCanBeAppended()
    {
        using var stream = GetStream(TestFiles.Strict01);
        using var view = WDocumentView.Open(stream);
        using var document = WDocument.OpenForAppend(Create(Text("Existing")));

        document.Append(view);

        using var merged = new MergedDocument(document.ToArray());
        await Assert.That(merged.Body.InnerText).EndsWith(view.MainPart.Document!.Body!.InnerText);
        foreach (var part in merged.Main.Parts)
        {
            using var content = new StreamReader(part.OpenXmlPart.GetStream());
            await Assert.That(await content.ReadToEndAsync()).DoesNotContain("http://purl.oclc.org/ooxml");
        }
    }

    [Test]
    public async Task ManyDocumentsCanBeAppended()
    {
        using var document = WDocument.Create();
        var source = Rich();
        for (var i = 0; i < 20; i++)
        {
            using var view = WDocumentView.Open(source);
            document.Append(view);
        }

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Sections.Count).IsEqualTo(20);
        await Assert.That(merged.Body.Descendants<W.NumberingId>().Select(_ => _.Val!.Value).Distinct().Count()).IsEqualTo(20);
        // One template gives its styles once.
        await Assert.That(merged.Styles.Select(_ => _.StyleName!.Val!.Value).Count(_ => _!.StartsWith("heading 1", StringComparison.Ordinal))).IsEqualTo(1);
    }

    const string pageSettings =
        """
        <w:mirrorMargins/><w:defaultTabStop w:val="567"/><w:autoHyphenation/>
        <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="12"/></w:compat>
        """;

    /// <summary>
    /// These are once per document. A new one has none of them, so it gets those of the first
    /// document that is appended.
    /// </summary>
    [Test]
    public async Task ANewDocumentGetsTheSettingsOfTheFirst()
    {
        using var merged = AppendToNew(Create(Text("Added"), settings: pageSettings));

        await Assert.That(merged.Settings.GetFirstChild<W.MirrorMargins>()).IsNotNull();
        await Assert.That(merged.Settings.GetFirstChild<W.DefaultTabStop>()!.Val!.Value).IsEqualTo((short) 567);
        await Assert.That(merged.Settings.GetFirstChild<W.AutoHyphenation>()).IsNotNull();
        // What it has itself stays.
        await Assert.That(merged.Settings.Descendants<W.CompatibilitySetting>().Single(_ => _.Name!.Value == W.CompatSettingNameValues.CompatibilityMode).Val!.Value)
            .IsEqualTo("15");
    }

    [Test]
    public async Task ADocumentWithContentKeepsItsSettings()
    {
        using var merged = Append(
            Create(Text("Existing"), settings: """<w:defaultTabStop w:val="720"/>"""),
            Create(Text("Added"), settings: pageSettings));

        await Assert.That(merged.Settings.GetFirstChild<W.MirrorMargins>()).IsNull();
        await Assert.That(merged.Settings.GetFirstChild<W.DefaultTabStop>()!.Val!.Value).IsEqualTo((short) 720);
        await Assert.That(merged.Settings.GetFirstChild<W.AutoHyphenation>()).IsNull();
    }

    /// <summary>
    /// Text from a web page has its margins in another part.
    /// </summary>
    [Test]
    public async Task MarginsOfABlockFromTheWebAreKept()
    {
        static byte[] Document(int margin) =>
            Create(
                Text($"Margin {margin}", """<w:divId w:val="5"/>"""),
                parts: _ => _.AddNewPart<WebSettingsPart>().WebSettings = new(
                    Root(
                        "w:webSettings",
                        $"""
                         <w:divs><w:div w:id="5">
                           <w:marLeft w:val="{margin}"/><w:marRight w:val="0"/><w:marTop w:val="0"/><w:marBottom w:val="0"/>
                         </w:div></w:divs>
                         """)));

        using var merged = Append(Document(100), Document(200));

        var blocks = merged.Main.WebSettingsPart!.WebSettings!.Descendants<W.Div>().ToList();
        string? MarginOf(string text)
        {
            var id = merged.Paragraph(text).ParagraphProperties!.GetFirstChild<W.DivId>()!.Val!.Value;
            return blocks.Single(_ => _.Id!.Value == id).LeftMarginDiv!.Val!.Value;
        }

        await Assert.That(MarginOf("Margin 100")).IsEqualTo("100");
        await Assert.That(MarginOf("Margin 200")).IsEqualTo("200");
    }
}
