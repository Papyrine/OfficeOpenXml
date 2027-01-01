using static AppendHelper;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// An appended document keeps its pages: their size, margins, headers and footers.
/// </summary>
public class AppendSectionTests
{
    const string a4 = """<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>""";
    const string landscape = """<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="600" w:bottom="500" w:left="400" w:header="300" w:footer="200" w:gutter="0"/><w:cols w:num="2" w:space="300"/>""";

    static string Section(string content) =>
        $"<w:sectPr>{content}</w:sectPr>";

    static byte[] Existing() =>
        Create(Text("Existing") + Section(a4));

    static string Page(W.SectionProperties section)
    {
        var size = section.GetFirstChild<W.PageSize>();
        var margins = section.GetFirstChild<W.PageMargin>();
        return $"{size?.Width} x {size?.Height}, {margins?.Top} {margins?.Left}";
    }

    static W.SectionMarkValues? StartOf(W.SectionProperties section) =>
        section.GetFirstChild<W.SectionType>()?.Val?.Value;

    [Test]
    public async Task EachSectionKeepsItsPages()
    {
        var source = Create(
            Text("First", Section(landscape)) +
            Text("Second") +
            Section(a4.Replace("1440", "2000")));

        using var merged = Append(Existing(), source);

        await Assert.That(merged.Sections.Select(Page)).IsEquivalentTo(
            [
                "11906 x 16838, 1440 1440",
                "15840 x 12240, 720 400",
                "11906 x 16838, 2000 2000"
            ],
            CollectionOrdering.Matching);
        var columns = merged.Sections[1].GetFirstChild<W.Columns>()!;
        await Assert.That(columns.ColumnCount!.Value).IsEqualTo((short) 2);
        await Assert.That(columns.Space!.Value).IsEqualTo("300");
    }

    /// <summary>
    /// The section of the existing document ends in its last paragraph. A paragraph that is added for
    /// that could be the line that doesn't fit on the page.
    /// </summary>
    [Test]
    public async Task NoParagraphIsAdded()
    {
        using var merged = Append(Existing(), Create(Text("Added") + Section(landscape)));

        await Assert.That(merged.Paragraphs.Select(_ => _.InnerText)).IsEquivalentTo(
            ["Existing", "Added"],
            CollectionOrdering.Matching);
        await Assert.That(merged.Paragraphs[0].ParagraphProperties!.SectionProperties).IsNotNull();
        await Assert.That(merged.Body.LastChild).IsTypeOf<W.SectionProperties>();
    }

    [Test]
    public async Task ADocumentThatEndsWithATableGetsAParagraphThatDoesNotShow()
    {
        var existing = Create(
            """<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>""" +
            Section(a4));

        using var merged = Append(existing, Create(Text("Added") + Section(a4)));

        var end = merged.Paragraphs[0].ParagraphProperties!;
        await Assert.That(end.SectionProperties).IsNotNull();
        await Assert.That(end.SpacingBetweenLines!.Line!.Value).IsEqualTo("1");
        await Assert.That(end.SpacingBetweenLines.LineRule!.Value).IsEqualTo(W.LineSpacingRuleValues.Exact);
    }

    [Test]
    public async Task TheNextPageIsTheDefaultStart()
    {
        using var merged = Append(
            Existing(),
            Create(Text("Added") + Section("""<w:type w:val="evenPage"/>""" + a4)));

        await Assert.That(StartOf(merged.Sections[1])).IsEqualTo(W.SectionMarkValues.NextPage);
    }

    [Test]
    [Arguments(WSectionStart.Continuous, "continuous")]
    [Arguments(WSectionStart.OddPage, "oddPage")]
    [Arguments(WSectionStart.EvenPage, "evenPage")]
    public async Task TheStartCanBeChosen(WSectionStart start, string expected)
    {
        var source = Create(Text("First", Section(a4)) + Text("Second") + Section(a4));

        using var merged = Append(
            Existing(),
            source,
            new()
            {
                Start = start
            });

        await Assert.That(merged.Sections[1].GetFirstChild<W.SectionType>()!.Val!.InnerText).IsEqualTo(expected);
        // The others start as they did.
        await Assert.That(StartOf(merged.Sections[2])).IsNull();
    }

    [Test]
    public async Task PageNumbersContinue()
    {
        using var merged = Append(Existing(), Create(Text("Added") + Section(a4)));

        await Assert.That(merged.Sections[1].GetFirstChild<W.PageNumberType>()).IsNull();
    }

    [Test]
    public async Task PageNumbersCanRestart()
    {
        var source = Create(
            Text("First", Section(a4)) +
            Text("Second") +
            Section(a4 + """<w:pgNumType w:fmt="lowerRoman"/>"""));

        using var merged = Append(
            Existing(),
            source,
            new()
            {
                RestartPageNumbers = true
            });

        await Assert.That(merged.Sections.Select(_ => _.GetFirstChild<W.PageNumberType>()?.Start?.Value))
            .IsEquivalentTo([null, 1, (int?) null], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task AStatedPageNumberIsKept(bool restart)
    {
        var source = Create(Text("Added") + Section(a4 + """<w:pgNumType w:start="7"/>"""));

        using var merged = Append(
            Existing(),
            source,
            new()
            {
                RestartPageNumbers = restart
            });

        await Assert.That(merged.Sections[1].GetFirstChild<W.PageNumberType>()!.Start!.Value).IsEqualTo(7);
    }

    /// <summary>
    /// Word takes the space after a paragraph off the one before the next, also on a new page.
    /// </summary>
    [Test]
    public async Task TheSpaceAfterTheExistingContentDoesNotReachTheNextPage()
    {
        using var merged = Append(
            Create(Text("Existing", """<w:spacing w:after="400" w:afterLines="100"/>""") + Section(a4)),
            Create(Text("Added") + Section(a4)));

        var spacing = merged.Paragraphs[0].ParagraphProperties!.SpacingBetweenLines!;
        await Assert.That(spacing.After!.Value).IsEqualTo("0");
        await Assert.That(spacing.AfterLines!.Value).IsEqualTo(0);
    }

    [Test]
    public async Task OnTheSamePageTheSpaceAfterStays()
    {
        using var merged = Append(
            Create(Text("Existing", """<w:spacing w:after="400"/>""") + Section(a4)),
            Create(Text("Added") + Section(a4)),
            new()
            {
                Start = WSectionStart.Continuous
            });

        await Assert.That(merged.Paragraphs[0].ParagraphProperties!.SpacingBetweenLines!.After!.Value).IsEqualTo("400");
    }

    /// <summary>
    /// Word leaves this space out at the start of a document, but not at the start of a section.
    /// </summary>
    [Test]
    public async Task TheAutomaticSpaceBeforeTheFirstParagraphStaysAway()
    {
        const string automatic = """<w:spacing w:before="100" w:beforeAutospacing="1"/>""";
        var source = Create(Text("First", automatic) + Text("Second", automatic) + Section(a4));

        using var merged = Append(Existing(), source);

        await Assert.That(merged.Paragraph("First").ParagraphProperties!.SpacingBetweenLines!.BeforeAutoSpacing!.Value).IsFalse();
        await Assert.That(merged.Paragraph("First").ParagraphProperties!.SpacingBetweenLines!.Before!.Value).IsEqualTo("0");
        await Assert.That(merged.Paragraph("Second").ParagraphProperties!.SpacingBetweenLines!.BeforeAutoSpacing!.Value).IsTrue();
    }

    /// <summary>
    /// Word uses the page size of the computer then, which can't be written into a document.
    /// </summary>
    [Test]
    public async Task WithoutSectionPropertiesInEitherThereAreStillNone()
    {
        using var merged = Append(Create(Text("Existing")), Create(Text("Added")));

        await Assert.That(merged.Sections).IsEmpty();
        await Assert.That(merged.Paragraphs.Count).IsEqualTo(3);
        await Assert.That(merged.Paragraphs[1].ParagraphProperties!.PageBreakBefore).IsNotNull();
    }

    [Test]
    public async Task WithoutSectionPropertiesAnExistingDocumentGetsTheSizeOfTheOther()
    {
        using var merged = Append(Create(Text("Existing")), Create(Text("Added") + Section(landscape)));

        await Assert.That(merged.Sections.Count).IsEqualTo(2);
        await Assert.That(Page(merged.Sections[0])).IsEqualTo("15840 x 12240,  ");
    }

    [Test]
    public async Task WithoutSectionPropertiesAnAppendedDocumentGetsTheSizeOfTheOther()
    {
        using var merged = Append(Existing(), Create(Text("Added")));

        await Assert.That(merged.Sections.Count).IsEqualTo(2);
        await Assert.That(Page(merged.Sections[1])).IsEqualTo("11906 x 16838,  ");
    }

    [Test]
    public async Task ADocumentWithoutContentAddsNothing()
    {
        var existing = Existing();

        using var merged = Append(existing, Create(Section(landscape)));

        await Assert.That(merged.Sections.Count).IsEqualTo(1);
        await Assert.That(merged.Paragraphs.Count).IsEqualTo(1);
    }

    static byte[] WithHeader(string text, string section = a4, string settings = "", string types = "default") =>
        Create(
            Text(text) +
            Section(
                string.Concat(types.Split(' ').Select(_ => $"""<w:headerReference w:type="{_}" r:id="header-{_}"/>""")) +
                section),
            settings: settings,
            parts: main =>
            {
                foreach (var type in types.Split(' '))
                {
                    main.AddNewPart<HeaderPart>($"header-{type}").Header = new(Root("w:hdr", Text($"{text} {type}")));
                }
            });

    [Test]
    public async Task EachDocumentKeepsItsHeader()
    {
        using var merged = Append(WithHeader("Existing"), WithHeader("Added"));

        await Assert.That(merged.Sections.Select(_ => merged.Header(_)!)).IsEquivalentTo(
            ["Existing default", "Added default"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// A section without a header has the one of the section before it.
    /// </summary>
    [Test]
    public async Task ADocumentWithoutAHeaderDoesNotGetTheExistingOne()
    {
        var source = Create(Text("First", Section(a4)) + Text("Second") + Section(a4));

        using var merged = Append(WithHeader("Existing"), source);

        await Assert.That(merged.Header(merged.Sections[0])).IsEqualTo("Existing default");
        await Assert.That(merged.Header(merged.Sections[1])).IsEqualTo("");
        // This one has the blank one too, because it still gets the one of the section before it.
        await Assert.That(merged.Header(merged.Sections[2])).IsNull();
    }

    [Test]
    public async Task WithoutHeadersInTheExistingDocumentNoneIsAdded()
    {
        using var merged = Append(Existing(), Create(Text("Added") + Section(a4)));

        await Assert.That(merged.Main.HeaderParts).IsEmpty();
        await Assert.That(merged.Main.FooterParts).IsEmpty();
    }

    /// <summary>
    /// A header that reaches below the margin moves the text, also when there is nothing in it.
    /// </summary>
    [Test]
    public async Task ABlankHeaderDoesNotMoveTheText()
    {
        var source = Create(Text("Added") + Section(a4.Replace("w:top=\"1440\"", "w:top=\"500\"")));

        using var merged = Append(WithHeader("Existing"), source);

        var margins = merged.Sections[1].GetFirstChild<W.PageMargin>()!;
        await Assert.That(margins.Top!.Value).IsEqualTo(500);
        await Assert.That(margins.Header!.Value).IsEqualTo(0u);
        await Assert.That(margins.Footer!.Value).IsEqualTo(708u);
    }

    [Test]
    public async Task AHeaderOfSeveralSectionsIsCopiedOnce()
    {
        const string reference = """<w:headerReference w:type="default" r:id="shared"/>""";
        var source = Create(
            Text("First", Section(reference + a4)) + Text("Second") + Section(reference + a4),
            parts: _ => _.AddNewPart<HeaderPart>("shared").Header = new(Root("w:hdr", Text("Shared"))));

        using var merged = Append(Existing(), source);

        await Assert.That(merged.Main.HeaderParts.Count()).IsEqualTo(1);
        await Assert.That(merged.Header(merged.Sections[1])).IsEqualTo("Shared");
        await Assert.That(merged.Header(merged.Sections[2])).IsEqualTo("Shared");
    }

    /// <summary>
    /// Whether even pages have a header of their own is one setting for the whole document.
    /// </summary>
    [Test]
    public async Task EvenPagesOfTheExistingDocumentKeepTheHeaderTheyHad()
    {
        using var merged = Append(
            WithHeader("Existing"),
            WithHeader("Added", settings: "<w:evenAndOddHeaders/>", types: "default even"));

        await Assert.That(merged.Settings.GetFirstChild<W.EvenAndOddHeaders>()).IsNotNull();
        await Assert.That(merged.Sections.Select(_ => merged.Referenced<W.HeaderReference>(_, W.HeaderFooterValues.Even)!))
            .IsEquivalentTo(["Existing default", "Added even"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task EvenPagesOfTheAppendedDocumentKeepTheHeaderTheyHad()
    {
        // The one for even pages is there, but its document doesn't show it.
        using var merged = Append(
            WithHeader("Existing", settings: "<w:evenAndOddHeaders/>", types: "default even"),
            WithHeader("Added", types: "default even"));

        await Assert.That(merged.Sections.Select(_ => merged.Referenced<W.HeaderReference>(_, W.HeaderFooterValues.Even)!))
            .IsEquivalentTo(["Existing even", "Added default"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AFirstPageKeepsItsHeader()
    {
        using var merged = Append(
            WithHeader("Existing", a4 + "<w:titlePg/>", types: "default first"),
            WithHeader("Added"));

        await Assert.That(merged.Referenced<W.HeaderReference>(merged.Sections[0], W.HeaderFooterValues.First)).IsEqualTo("Existing first");
        // It doesn't show, but the next section with a first page would get it.
        await Assert.That(merged.Referenced<W.HeaderReference>(merged.Sections[1], W.HeaderFooterValues.First)).IsEqualTo("");
        await Assert.That(merged.Sections[1].GetFirstChild<W.TitlePage>()).IsNull();
    }

    /// <summary>
    /// The side with the room for binding depends on the orientation of the first section in the file.
    /// </summary>
    [Test]
    [Arguments(false, false, "", "", 1000, 1000, 300)]
    [Arguments(false, true, "", "", 1000, 1300, 0)]
    [Arguments(true, false, "", "", 1000, 1300, 0)]
    [Arguments(false, false, "<w:gutterAtTop/>", "", 1000, 1300, 0)]
    [Arguments(false, false, "", "<w:gutterAtTop/>", 1300, 1000, 0)]
    public async Task TheRoomForBindingStaysAtItsSide(
        bool existingIsLandscape,
        bool sourceIsLandscape,
        string existingSettings,
        string sourceSettings,
        int top,
        int left,
        int gutter)
    {
        static string Pages(bool isLandscape) =>
            Section(
                $"""
                 <w:pgSz w:w="12000" w:h="12000"{(isLandscape ? " w:orient=\"landscape\"" : "")}/>
                 <w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="500" w:footer="500" w:gutter="300"/>
                 """);

        using var merged = Append(
            Create(Text("Existing") + Pages(existingIsLandscape), settings: existingSettings),
            Create(Text("Added") + Pages(sourceIsLandscape), settings: sourceSettings));

        var margins = merged.Sections[1].GetFirstChild<W.PageMargin>()!;
        await Assert.That((margins.Top!.Value, margins.Left!.Value, margins.Gutter!.Value))
            .IsEqualTo((top, (uint) left, (uint) gutter));
    }

    /// <summary>
    /// Numbers that run through a document would count the lines of the existing one too.
    /// </summary>
    [Test]
    public async Task LineNumbersStartAgain()
    {
        const string numbers = """<w:lnNumType w:countBy="1" w:restart="continuous"/>""";
        var source = Create(Text("First", Section(a4 + numbers)) + Text("Second") + Section(a4 + numbers));

        using var merged = Append(Existing(), source);

        await Assert.That(merged.Sections.Select(_ => _.GetFirstChild<W.LineNumberType>()?.Restart?.InnerText))
            .IsEquivalentTo([null, "newSection", "continuous"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ANewDocumentHasOnlyThePagesOfTheAppendedOne()
    {
        using var merged = AppendToNew(WithHeader("Added", landscape));

        await Assert.That(merged.Sections.Count).IsEqualTo(1);
        await Assert.That(merged.Paragraphs.Count).IsEqualTo(1);
        await Assert.That(Page(merged.Sections[0])).IsEqualTo("15840 x 12240, 720 400");
        await Assert.That(StartOf(merged.Sections[0])).IsNull();
        await Assert.That(merged.Header(merged.Sections[0])).IsEqualTo("Added default");
    }

    [Test]
    public async Task ContentAddedAfterwardsIsInTheLastSection()
    {
        using var document = WDocument.Create();
        document.Body.Section.PageSetup.SetA4();
        var existing = document.Body.AddParagraph("Existing").Style("Normal");
        using (var view = WDocumentView.Open(Create(Text("Added") + Section(landscape))))
        {
            document.Append(view);
        }

        document.Body.Paragraph("After");
        // The formatting of a paragraph is written again each time, without its section.
        existing.Alignment(WParagraphAlignment.Center);

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Paragraphs.Select(_ => _.InnerText)).IsEquivalentTo(
            ["Existing", "Added", "After"],
            CollectionOrdering.Matching);
        await Assert.That(merged.Sections.Count).IsEqualTo(2);
        await Assert.That(merged.Paragraphs[0].ParagraphProperties!.SectionProperties).IsNotNull();
        await Assert.That(merged.Paragraphs[0].ParagraphProperties!.Justification).IsNotNull();
        await Assert.That(Page(merged.Sections[1])).IsEqualTo("15840 x 12240, 720 400");
    }

    [Test]
    public async Task ASectionCanBeAddedAfterwards()
    {
        using var document = WDocument.OpenForAppend(Existing());
        using (var view = WDocumentView.Open(WithHeader("Added", landscape)))
        {
            document.Append(view);
        }

        document.Body.AddSection().PageSetup.SetA4();
        document.Body.Paragraph("After");

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        await Assert.That(merged.Sections.Count).IsEqualTo(3);
        await Assert.That(Page(merged.Sections[1])).IsEqualTo("15840 x 12240, 720 400");
        await Assert.That(Page(merged.Sections[2])).StartsWith("11906 x 16838");
    }
}
