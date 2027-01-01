using W = OfficeOpenXml.Wordprocessing;

public class ReadTests
{
    [Test]
    public async Task TextOfEverything()
    {
        using var stream = new MemoryStream();
        using (var written = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            written.AddMainDocumentPart().Document = new(new W.Body(
                """
                <w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:p>
                    <w:pPr><w:keepNext/></w:pPr>
                    <w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t></w:r>
                    <w:r><w:tab/><w:t>two</w:t><w:br/><w:cr/><w:ptab w:relativeTo="margin" w:alignment="left" w:leader="none"/><w:noBreakHyphen/><w:softHyphen/><w:sym w:font="Symbol" w:char="0041"/></w:r>
                  </w:p>
                  <w:p/>
                  <w:tbl>
                    <w:tr>
                      <w:tc><w:p/></w:tc>
                      <w:tc>
                        <w:p><w:hyperlink w:anchor="a"><w:r><w:t>link</w:t></w:r><w:r><w:t xml:space="preserve"> text</w:t></w:r></w:hyperlink></w:p>
                        <w:p><w:r><w:t>last</w:t></w:r></w:p>
                      </w:tc>
                    </w:tr>
                    <w:tr><w:tc><w:p/></w:tc></w:tr>
                  </w:tbl>
                  <w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>
                </w:body>
                """));
        }

        using var read = WDocumentView.Open(stream.ToArray());
        var paragraphs = read.Body.Paragraphs.ToList();
        var table = read.Body.Tables.Single();

        // Empty paragraphs, cells and rows still have their separators
        await Assert.That(read.Text).IsEqualTo("one\ttwo\n\n\t\u2011\u00ADA\n\n\tlink text\nlast\n\n12");
        await Assert.That(table.Text).IsEqualTo("\tlink text\nlast\n");
        await Assert.That(table.Rows.First().Text).IsEqualTo("\tlink text\nlast");
        await Assert.That(table.Rows.First().Cells.Last().Text).IsEqualTo("link text\nlast");
        await Assert.That(paragraphs[1].Text).IsEqualTo("");
        await Assert.That(read.Body.AllParagraphs.SelectMany(_ => _.Hyperlinks).Single().Text).IsEqualTo("link text");
        await Assert.That(paragraphs[2].Fields.Single()).IsEqualTo(new("PAGE", "12"));
    }

    [Test]
    public async Task RoundTripsContentAndFormatting()
    {
        byte[] bytes;
        using (var written = WDocument.Create())
        {
            written.Body.Paragraph("Heading", "Heading1");
            written.Body.AddParagraph(
                _ => _
                    .Append("bold ", _ => _.Bold = true)
                    .Append("normal"));
            written.Body.AddTable(
                _ => _
                    .Width(WWidth.Percent(100))
                    .HeaderRow("Name", "Value")
                    .Row("a", "1"));
            bytes = written.ToArray();
        }

        using var read = WDocumentView.Open(bytes);

        var paragraphs = read.Body.Paragraphs.ToList();
        await Assert.That(paragraphs[0].StyleId).IsEqualTo("Heading1");
        await Assert.That(paragraphs[1].Text).IsEqualTo("bold normal");
        await Assert.That(paragraphs[1].Runs.First().Font.Bold.IsOn).IsTrue();
        await Assert.That(paragraphs[1].Runs.Last().Font.Bold.IsSet).IsFalse();

        var table = read.Body.Tables.Single();
        await Assert.That(table.Format.Width).IsEqualTo(WWidth.Percent(100));
        await Assert.That(table.Rows.First().IsHeader).IsTrue();
        await Assert.That(table.Rows.Last().Cells.Select(_ => _.Text)).IsEquivalentTo(["a", "1"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task UnitsSurviveTheRoundTrip()
    {
        byte[] bytes;
        using (var written = WDocument.Create())
        {
            var paragraph = written.Body.AddParagraph("sized");
            paragraph.Format.LeftIndent = WLength.FromCentimeters(2);
            paragraph.Format.SpaceAfter = WLength.FromPoints(6);
            paragraph.AddRun("text").Font.Size = WLength.FromPoints(13.5);
            bytes = written.ToArray();
        }

        using var read = WDocumentView.Open(bytes);
        var sized = read.Body.Paragraphs.Single();

        // Twips and half-points are both integers, so a round trip is exact only where the value
        // lands on one. 13.5pt is 27 half-points, and 2cm is 1134 twips.
        await Assert.That(sized.Format.SpaceAfter!.Value.TotalPoints).IsEqualTo(6);
        await Assert.That(sized.Format.LeftIndent!.Value.TotalCentimeters).IsEqualTo(2).Within(0.001);
        await Assert.That(sized.Runs.Last().Font.Size!.Value.TotalPoints).IsEqualTo(13.5);
    }

    [Test]
    public async Task EffectiveFontWalksTheBasedOnChain()
    {
        using var read = Read(
            document =>
            {
                document.Styles.SetDefaults(_ => _.Name = "Calibri");
                document.Styles.Add(
                    WStyleKind.Paragraph,
                    "Base",
                    "Base",
                    style =>
                    {
                        style.Font.Size = WLength.FromPoints(10);
                        style.Font.Italic = WToggle.On;
                    });
                document.Styles.Add(
                    WStyleKind.Paragraph,
                    "Derived",
                    "Derived",
                    style =>
                    {
                        style.BasedOn = "Base";
                        style.Font.Size = WLength.FromPoints(14);
                    });
                document.Body.Paragraph("text", "Derived");
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);

        // Name from the document defaults, italic from the base style, size from the derived one:
        // each level overlays only what it states.
        await Assert.That(font.Name).IsEqualTo("Calibri");
        await Assert.That(font.Italic.IsOn).IsTrue();
        await Assert.That(font.Size!.Value.TotalPoints).IsEqualTo(14);
    }

    [Test]
    public async Task DirectFormattingBeatsEveryStyle()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(WStyleKind.Paragraph, "Loud", "Loud", _ => _.Font.Bold = WToggle.On);
                var paragraph = document.Body.AddParagraph();
                paragraph.Style("Loud");
                paragraph.AddRun("quiet").Font.Bold = WToggle.Off;
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);

        // The three-state toggle earning its keep: a plain bool could not express this, because
        // its false is indistinguishable from having said nothing.
        await Assert.That(font.Bold.IsOff).IsTrue();
    }

    [Test]
    public async Task ParagraphStyleOutranksTableStyle()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(WStyleKind.Table, "Branded", "Branded", _ => _.Font.Name = "Georgia");
                document.Styles.Add(WStyleKind.Paragraph, "Normal", "Normal", _ => _.Font.Name = "Calibri");
                document.Body.Paragraph("cell text", "Normal");
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph, tableStyleId: "Branded");

        // The precedence rule that catches everybody: a table style sits below the paragraph style,
        // so branding a table through its table style alone loses to whatever Normal says. Naming
        // it here rather than leaving it to be rediscovered is most of why the resolver exists.
        await Assert.That(font.Name).IsEqualTo("Calibri");
    }

    [Test]
    public async Task EffectiveFormatCarriesTheStyleThatSuppliedIt()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(
                    WStyleKind.Paragraph,
                    "Quote",
                    "Quote",
                    style =>
                    {
                        style.ParagraphFormat.LeftIndent = WLength.FromInches(0.5);
                        style.ParagraphFormat.Alignment = WParagraphAlignment.Center;
                    });
                var paragraph = document.Body.AddParagraph("quoted");
                paragraph.Style("Quote");
                paragraph.Format.Alignment = WParagraphAlignment.Right;
            });

        var format = read.Formatting.FormatFor(read.Body.Paragraphs.Single());

        await Assert.That(format.LeftIndent!.Value.TotalInches).IsEqualTo(0.5).Within(0.001);
        await Assert.That(format.Alignment).IsEqualTo(WParagraphAlignment.Right);
        await Assert.That(format.StyleId).IsEqualTo("Quote");
    }

    [Test]
    public async Task AStyleChainThatLoopsDoesNotHang()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(WStyleKind.Paragraph, "A", "A", _ => _.BasedOn = "B");
                document.Styles.Add(WStyleKind.Paragraph, "B", "B", _ => _.BasedOn = "A");
                document.Body.Paragraph("text", "A");
            });

        var paragraph = read.Body.Paragraphs.Single();

        // A hand-edited template can carry a cycle, and walking it naively never terminates.
        await Assert.That(
            () => read.Formatting.FontFor(paragraph.Runs.Single(), paragraph))
            .ThrowsNothing();
    }

    [Test]
    public async Task SectionsAndPageSetupAreReadBack()
    {
        using var read = Read(
            document =>
            {
                document.Body.Section.PageSetup.SetA4();
                document.Body.Paragraph("Portrait.");
                document.Body.AddSection().PageSetup.SetA4(WPageOrientation.Landscape);
                document.Body.Paragraph("Landscape.");
            });

        var sections = read.Sections.ToList();

        await Assert.That(sections).Count().IsEqualTo(2);
        await Assert.That(sections[0].PageSetup.Orientation).IsEqualTo(WPageOrientation.Portrait);
        await Assert.That(sections[1].PageSetup.Orientation).IsEqualTo(WPageOrientation.Landscape);
    }

    [Test]
    public async Task HeadersAreReachableFromTheirSection()
    {
        using var read = Read(
            document =>
            {
                document.Body.Section.AddHeader().Paragraph("OFFICIAL");
                document.Body.Paragraph("Body.");
            });

        var header = read.Sections.Last().Headers.Single();

        await Assert.That(header.Key).IsEqualTo(WHeaderFooterKind.Default);
        await Assert.That(header.Value.Text).IsEqualTo("OFFICIAL");
    }

    [Test]
    public async Task StylesAreReadBackWithTheirInheritance()
    {
        using var read = Read(_ => _.Styles.EnsureBuiltIn(WBuiltInStyle.TableGrid));

        var grid = read.Styles[WBuiltInStyle.TableGrid];

        await Assert.That(grid).IsNotNull();
        await Assert.That(grid!.Value.BasedOn).IsEqualTo("TableNormal");
        await Assert.That(grid.Value.Kind).IsEqualTo(WStyleKind.Table);
    }

    /// <summary>
    /// A style that was found before is remembered, and the styles can be changed through their elements.
    /// </summary>
    [Test]
    public async Task StylesAreFoundAfterTheyChange()
    {
        using var read = Read(_ => _.Styles.EnsureBuiltIn(WBuiltInStyle.TableGrid));
        var grid = read.Styles["TableGrid"]!.Value.ToOpenXml();
        var root = grid.Parent!;

        // Another id
        grid.StyleId = "Renamed";
        await Assert.That(read.Styles["TableGrid"]).IsNull();
        await Assert.That(read.Styles["Renamed"]!.Value.ToOpenXml()).IsSameReferenceAs(grid);

        // Its id used by another style
        var other = (W.Style) grid.CloneNode(true);
        other.StyleId = "TableGrid";
        root.AppendChild(other);
        await Assert.That(read.Styles["TableGrid"]!.Value.ToOpenXml()).IsSameReferenceAs(other);

        // Removed
        other.Remove();
        await Assert.That(read.Styles["TableGrid"]).IsNull();
        await Assert.That(read.Styles.Contains("TableGrid")).IsFalse();

        // All of them replaced
        read.MainPart.StyleDefinitionsPart!.Styles = new(other);
        await Assert.That(read.Styles["TableGrid"]!.Value.ToOpenXml()).IsSameReferenceAs(other);
        await Assert.That(read.Styles["Renamed"]).IsNull();
    }

    [Test]
    public async Task BookmarksAreReadBack()
    {
        using var read = Read(
            _ => _.Body.AddParagraph()
                .AddBookmark(_, "du3", _ => _.Append("The third update")));

        await Assert.That(read.Body.Paragraphs.Single().BookmarkNames).IsEquivalentTo(["du3"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task OpeningADocumentContinuesItsNumberingIdsRatherThanColliding()
    {
        byte[] bytes;
        int firstId;
        using (var written = WDocument.Create())
        {
            var list = written.Numbering.AddNumbered();
            firstId = list.NumberingId;
            written.Builder.ListItem(list).Writeln("one");
            bytes = written.ToArray();
        }

        // An expandable stream, because appending means writing back: a MemoryStream built over a
        // byte array is fixed-size and fails on the first write with an obscure message.
        var editable = new MemoryStream();
        editable.Write(bytes, 0, bytes.Length);
        editable.Position = 0;

        using var reopened = WDocument.OpenForAppend(editable);
        var second = reopened.Numbering.AddBullet();

        // Continuing rather than restarting is what stops a second call quietly taking over the
        // numbering of the first.
        await Assert.That(second.NumberingId).IsGreaterThan(firstId);
    }

    // Every definition of a list has to come before the first numbering that uses one, also when
    // the document had lists already.
    [Test]
    public void AListAddedToADocumentWithListsGoesBeforeTheirNumberings()
    {
        byte[] bytes;
        using (var written = WDocument.Create())
        {
            written.Builder.ListItem(written.Numbering.AddNumbered()).Writeln("one");
            bytes = written.ToArray();
        }

        using var reopened = WDocument.OpenForAppend(bytes);
        reopened.Builder.ListItem(reopened.Numbering.AddBullet()).Writeln("two");

        DocumentAssert.IsValid(reopened);
    }

    static WDocumentView Read(Action<WDocument> build)
    {
        using var document = WDocument.Create();
        build(document);
        return WDocumentView.Open(document.ToArray());
    }
}
