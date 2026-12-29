using OfficeOpenXml.Office2010.Word;
using OfficeOpenXml.Wordprocessing;
using Word2010 = OfficeOpenXml.Office2010.Word;

/// <summary>
/// Word 2010 added effects and typography to every w:rPr (MS-DOCX 2.2.1). The schema files only have them for a run and
/// a paragraph, and <c>SchemaCorrections</c> in the generator adds them for the defaults, styles and list numbers.
/// Without that, they were read as unknown elements there, and there were no properties for them.
/// </summary>
/// <remarks>
/// The same goes for w:highlight, w:rtl and w:cs, except that the schema files have the last two for list numbers.
/// Microsoft's notes on the standard say that Word doesn't allow those that are missing (MS-OI29500 2.1.245, 2.1.248,
/// 2.1.260 and 2.1.291), but Word 16.0 reads them, applies the highlight and writes them.
/// </remarks>
public class RunEffectsTests
{
    [Test]
    public async Task ReadsTheDefaultsThatWordWrites()
    {
        using var stream = GetStream(TestFiles.HelloWorldDocx);
        using var document = WordprocessingDocument.Open(stream, false);

        var defaults = GetStyles(document).DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!;

        await Assert.That(defaults.Ligatures!.Val!.Value).IsEqualTo(LigaturesValues.StandardContextual);
    }

    [Test]
    public async Task ReadsTheEffectsThatWordWrites()
    {
        using var stream = GetStream(TestFiles.RunEffects);
        using var document = WordprocessingDocument.Open(stream, false);

        var style = GetStyles(document).Elements<Style>().Single(_ => _.StyleId == "Effects").StyleRunProperties!;
        await Assert.That(GetEffects(style)).IsEquivalentTo(savedByWord, CollectionOrdering.Matching);
        await Assert.That(style.Glow!.GlowRadius!.Value).IsEqualTo(63500);
        await Assert.That(style.NumberingFormat!.Val!.Value).IsEqualTo(NumberFormValues.OldStyle);

        var number = document.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!
            .Descendants<NumberingSymbolRunProperties>()
            .Single(_ => _.Glow is not null);
        await Assert.That(GetEffects(number)).IsEquivalentTo(savedByWord, CollectionOrdering.Matching);
        await Assert.That(number.Ligatures!.Val!.Value).IsEqualTo(LigaturesValues.Standard);

        foreach (var part in new OpenXmlPart[] {document.MainDocumentPart.StyleDefinitionsPart!, document.MainDocumentPart.NumberingDefinitionsPart})
        {
            await Assert.That(part.RootElement!.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        }
    }

    [Test]
    public async Task ReadsTheHighlightsThatWordWrites()
    {
        using var stream = GetStream(TestFiles.RunHighlights);
        using var document = WordprocessingDocument.Open(stream, false);

        var styles = GetStyles(document);
        var numbering = document.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!;

        var style = styles.Elements<Style>().Single(_ => _.StyleId == "Marks").StyleRunProperties!;
        await Assert.That(style.Highlight!.Val!.Value).IsEqualTo(HighlightColorValues.Green);
        await Assert.That(style.RightToLeftText).IsNotNull();
        await Assert.That(style.ComplexScript).IsNotNull();

        var number = numbering.Descendants<NumberingSymbolRunProperties>().Single(_ => _.Highlight is not null);
        await Assert.That(number.Highlight!.Val!.Value).IsEqualTo(HighlightColorValues.Cyan);
        await Assert.That(number.RightToLeftText).IsNotNull();
        await Assert.That(number.ComplexScript).IsNotNull();

        var firstRow = styles.Descendants<TableStyleProperties>()
            .Single(_ => _.RunPropertiesBaseStyle?.Highlight is not null)
            .RunPropertiesBaseStyle!;
        await Assert.That(firstRow.Highlight!.Val!.Value).IsEqualTo(HighlightColorValues.Red);
        await Assert.That(firstRow.RightToLeftText).IsNotNull();
        await Assert.That(firstRow.ComplexScript).IsNotNull();
        await Assert.That(GetEffects(firstRow)).IsEquivalentTo(["glow", "ligatures"], CollectionOrdering.Matching);

        await Assert.That(styles.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        await Assert.That(numbering.Descendants<OpenXmlUnknownElement>()).IsEmpty();
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentsThatWordSavedAreValid(FileFormatVersions version)
    {
        foreach (var name in new[] {TestFiles.RunEffects, TestFiles.RunHighlights})
        {
            using var stream = GetStream(name);
            using var document = WordprocessingDocument.Open(stream, false);

            // Word writes attributes for the style of a table, which Office 2010 added to these two elements
            var errors = new OpenXmlValidator(version)
                .Validate(document)
                .Where(_ => version != FileFormatVersions.Office2007 || _.Node is not (ConditionalFormatStyle or TableLook))
                .Select(_ => $"{_.Id} {_.Path?.XPath}");

            await Assert.That(errors).IsEmpty();
        }
    }

    /// <summary>
    /// The highlight comes before the underline, and the direction before the emphasis mark, as in a run.
    /// </summary>
    [Test]
    public async Task HighlightAndDirectionAreInOrder()
    {
        OpenXmlCompositeElement[] elements =
        [
            new RunProperties(),
            new RunPropertiesBaseStyle(),
            new StyleRunProperties(),
            new NumberingSymbolRunProperties(),
        ];

        foreach (var element in elements)
        {
            OpenXmlElement[] children =
            [
                new Emphasis
                {
                    Val = EmphasisMarkValues.Dot
                },
                new ComplexScript(),
                new RightToLeftText(),
                new Underline
                {
                    Val = UnderlineValues.Single
                },
                new Highlight
                {
                    Val = HighlightColorValues.Yellow
                },
                new FontSizeComplexScript
                {
                    Val = "24"
                },
            ];

            foreach (var child in children)
            {
                element.AddChild(child);
            }

            await Assert.That(element.ChildElements.Select(_ => _.LocalName))
                .IsEquivalentTo(["szCs", "highlight", "u", "rtl", "cs", "em"], CollectionOrdering.Matching);
            await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(element)).IsEmpty();
        }
    }

    /// <summary>
    /// Word drops a w:rStyle in all three, so it stays invalid there although the standard allows it.
    /// </summary>
    [Test]
    public async Task CharacterStylesAreInvalid()
    {
        OpenXmlCompositeElement[] elements =
        [
            new RunPropertiesBaseStyle(),
            new StyleRunProperties(),
            new NumberingSymbolRunProperties(),
        ];

        foreach (var element in elements)
        {
            element.AppendChild(
                new RunStyle
                {
                    Val = "Strong"
                });

            await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(element).Select(_ => _.Id))
                .IsEquivalentTo(["Sch_InvalidElementContentExpectingComplex"], CollectionOrdering.Matching);
        }
    }

    /// <summary>
    /// They come after everything else, in the same order as in a run.
    /// </summary>
    [Test]
    public async Task EffectsAreInOrder()
    {
        OpenXmlCompositeElement[] elements =
        [
            new RunProperties(),
            new RunPropertiesBaseStyle(),
            new StyleRunProperties(),
            new NumberingSymbolRunProperties(),
        ];

        foreach (var element in elements)
        {
            foreach (var effect in CreateEffects().Reverse())
            {
                element.AddChild(effect);
            }

            element.AddChild(new Bold());

            await Assert.That(element.FirstChild).IsTypeOf<Bold>();
            await Assert.That(GetEffects(element))
                .IsEquivalentTo(CreateEffects().Select(_ => _.LocalName), CollectionOrdering.Matching);
            await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(element)).IsEmpty();
            await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(element)).IsNotEmpty();
        }
    }

    // Word doesn't keep the fill of the text in a style or in the number of a list
    static readonly string[] savedByWord = [.. CreateEffects().Select(_ => _.LocalName).Where(_ => _ != "textFill")];

    static IEnumerable<OpenXmlElement> CreateEffects() =>
    [
        new Glow(CreateColor())
        {
            GlowRadius = 63500
        },
        new Word2010.Shadow(CreateColor()),
        new Reflection(),
        new TextOutlineEffect(),
        new FillTextEffect(),
        new Scene3D(
            new Camera
            {
                PresetCameraType = PresetCameraTypeValues.OrthographicFront
            },
            new LightRig
            {
                LightRigType = LightRigTypeValues.ThreePoint,
                LightDirectionType = LightRigDirectionValues.Top,
            }),
        new Properties3D(),
        new Ligatures
        {
            Val = LigaturesValues.Standard
        },
        new Word2010.NumberingFormat
        {
            Val = NumberFormValues.OldStyle
        },
        new NumberSpacing
        {
            Val = NumberSpacingValues.Tabular
        },
        new StylisticSets(),
        new ContextualAlternatives(),
    ];

    static RgbColorModelHex CreateColor() =>
        new()
        {
            Val = "FF0000"
        };

    static IEnumerable<string> GetEffects(OpenXmlElement element) =>
        element.ChildElements
            .Where(_ => _.Prefix == "w14")
            .Select(_ => _.LocalName);

    static Styles GetStyles(WordprocessingDocument document) =>
        document.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
}
