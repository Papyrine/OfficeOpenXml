using OfficeOpenXml.Presentation;
using Bibliography = OfficeOpenXml.Bibliography;
using PowerPoint2010 = OfficeOpenXml.Office2010.PowerPoint;
using Spreadsheet = OfficeOpenXml.Spreadsheet;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Which children <see cref="OpenXmlCompositeElement.AddChild"/> and the typed properties replace. Only one that can't
/// be there beside the new one is.
/// </summary>
public class ReplacedChildTests
{
    [Test]
    public async Task AddChildKeepsElementsThatCanRepeat()
    {
        var row = new Spreadsheet.Row(new Spreadsheet.Cell(), new Spreadsheet.Cell());
        var cell = new Spreadsheet.Cell();
        row.AddChild(cell);

        await Assert.That(Names(row)).IsEqualTo("c c c");
        await Assert.That(row.LastChild).IsSameReferenceAs(cell);

        var slides = new SlideIdList(new SlideId(), new SlideId());
        slides.AddChild(new SlideId());

        await Assert.That(Names(slides)).IsEqualTo("sldId sldId sldId");

        // Between others
        var worksheet = new Spreadsheet.Worksheet(new Spreadsheet.SheetData(), new Spreadsheet.ConditionalFormatting(), new Spreadsheet.PageMargins());
        var formatting = new Spreadsheet.ConditionalFormatting();
        worksheet.AddChild(formatting);

        await Assert.That(Names(worksheet)).IsEqualTo("sheetData conditionalFormatting conditionalFormatting pageMargins");
        await Assert.That(worksheet.ChildElements[2]).IsSameReferenceAs(formatting);
    }

    [Test]
    public async Task AddChildKeepsTheOthersOfAChoiceThatCanRepeat()
    {
        var run = new W.Run(new W.RunProperties(), new W.Text("one"), new W.Break());
        run.AddChild(new W.Text("two"));

        await Assert.That(Names(run)).IsEqualTo("rPr t br t");
        await Assert.That(run.InnerText).IsEqualTo("onetwo");

        var paragraph = new W.Paragraph(new W.ParagraphProperties(), new W.Run(), new W.Hyperlink());
        paragraph.AddChild(new W.Run());

        await Assert.That(Names(paragraph)).IsEqualTo("pPr r hyperlink r");

        var body = new W.Body(new W.Paragraph(), new W.Table(), new W.SectionProperties());
        body.AddChild(new W.Paragraph());

        await Assert.That(Names(body)).IsEqualTo("p tbl p sectPr");

        // The choice is in a group, which is the root of these
        var header = new W.Header(new W.Paragraph(), new W.Table());
        header.AddChild(new W.Paragraph());

        await Assert.That(Names(header)).IsEqualTo("p tbl p");
    }

    [Test]
    public async Task AddChildReplacesAnElementThatOccursOnce()
    {
        var run = new W.Run(new W.RunProperties(), new W.Text("one"));
        var runProperties = new W.RunProperties();
        run.AddChild(runProperties);

        await Assert.That(Names(run)).IsEqualTo("rPr t");
        await Assert.That(run.FirstChild).IsSameReferenceAs(runProperties);

        var body = new W.Body(new W.Paragraph(), new W.SectionProperties());
        var section = new W.SectionProperties();
        body.AddChild(section);

        await Assert.That(Names(body)).IsEqualTo("p sectPr");
        await Assert.That(body.LastChild).IsSameReferenceAs(section);

        var worksheet = new Spreadsheet.Worksheet(new Spreadsheet.SheetData(), new Spreadsheet.TableParts());
        var tableParts = new Spreadsheet.TableParts();
        worksheet.AddChild(tableParts);

        await Assert.That(Names(worksheet)).IsEqualTo("sheetData tableParts");
        await Assert.That(worksheet.LastChild).IsSameReferenceAs(tableParts);
    }

    [Test]
    public async Task AddChildReplacesTheOthersOfAChoiceThatOccursOnce()
    {
        var fieldChar = new W.FieldChar(new W.FieldData());
        fieldChar.AddChild(new W.FormFieldData());

        await Assert.That(Names(fieldChar)).IsEqualTo("ffData");

        // The fill is one of several elements in a sequence
        var properties = new ShapeProperties(
            new OfficeOpenXml.Drawing.Transform2D(),
            new OfficeOpenXml.Drawing.NoFill(),
            new OfficeOpenXml.Drawing.Outline());
        properties.AddChild(new OfficeOpenXml.Drawing.SolidFill());

        await Assert.That(Names(properties)).IsEqualTo("xfrm solidFill ln");
    }

    /// <summary>
    /// The schema data has these properties in a sequence that can repeat. Having one of them twice means nothing.
    /// </summary>
    [Test]
    public async Task AddChildReplacesPropertiesInASequenceThatCanRepeat()
    {
        var cellRun = new Spreadsheet.RunProperties(new Spreadsheet.Bold(), new Spreadsheet.FontSize {Val = 10});
        cellRun.AddChild(new Spreadsheet.FontSize {Val = 12});
        cellRun.AddChild(new Spreadsheet.Italic());

        await Assert.That(Names(cellRun)).IsEqualTo("b i sz");
        await Assert.That(cellRun.GetFirstChild<Spreadsheet.FontSize>()!.Val!.Value).IsEqualTo(12);

        var previous = new W.PreviousRunProperties(new W.Bold(), new W.FontSize {Val = "20"});
        previous.AddChild(new W.FontSize {Val = "24"});

        await Assert.That(Names(previous)).IsEqualTo("b sz");
        await Assert.That(previous.GetFirstChild<W.FontSize>()!.Val!.Value).IsEqualTo("24");

        // When the schema has another sequence like these, decide if AddChild should replace its elements too
        var parents = typeof(OpenXmlElement).Assembly.GetTypes()
            .Where(_ => !_.IsAbstract && typeof(OpenXmlCompositeElement).IsAssignableFrom(_) && _.GetConstructor([]) is not null)
            .Where(_ => ((OpenXmlElement) Activator.CreateInstance(_)!).Metadata.Particle?.Particle is { } particle && HasRepeatedSequence(particle, false))
            .Select(_ => _.FullName!)
            .Order(StringComparer.Ordinal);

        await Assert.That(string.Join("\n", parents)).IsEqualTo(
            """
            OfficeOpenXml.Spreadsheet.RunProperties
            OfficeOpenXml.Wordprocessing.PreviousParagraphMarkRunProperties
            OfficeOpenXml.Wordprocessing.PreviousRunProperties
            """.ReplaceLineEndings("\n"));
    }

    /// <summary>
    /// These elements have a property for each child, although the schema has the children in a choice that can repeat.
    /// </summary>
    [Test]
    public async Task PropertyOnlyReplacesItsOwnElement()
    {
        var source = new Bibliography.Source
        {
            Title = new("A title"),
            City = new("A city"),
            Year = new("2020")
        };

        await Assert.That(Names(source)).IsEqualTo("Title City Year");

        source.City = new("Another city");

        await Assert.That(source.Title!.Text).IsEqualTo("A title");
        await Assert.That(source.City!.Text).IsEqualTo("Another city");
        await Assert.That(source.Elements<Bibliography.City>()).Count().IsEqualTo(1);
        await Assert.That(source.Year!.Text).IsEqualTo("2020");

        source.City = null;

        await Assert.That(Names(source)).IsEqualTo("Title Year");

        var authors = new Bibliography.AuthorList
        {
            Author = new(),
            Editor = new()
        };

        await Assert.That(Names(authors)).IsEqualTo("Author Editor");

        var events = new PowerPoint2010.ShowEventRecordList
        {
            PlayEventRecord = new(),
            StopEventRecord = new()
        };

        await Assert.That(Names(events)).IsEqualTo("playEvt stopEvt");
    }

    [Test]
    public async Task PropertyReplacesTheOthersOfAChoiceThatOccursOnce()
    {
        var fieldChar = new W.FieldChar
        {
            FieldData = new(),
            FormFieldData = new()
        };

        await Assert.That(Names(fieldChar)).IsEqualTo("ffData");
        await Assert.That(fieldChar.FieldData).IsNull();
    }

    /// <summary>
    /// A new one goes where a child that belongs there goes, also when a comment is beside the ones of the same type.
    /// </summary>
    [Test]
    public async Task RepeatedElementGoesAfterAllThatBelongBeforeIt()
    {
        var body = new W.Body(new W.Paragraph(), Comment(), new W.SectionProperties());
        body.AddChild(new W.Paragraph());

        await Assert.That(Names(body)).IsEqualTo("p #comment p sectPr");

        var row = new Spreadsheet.Row(new Spreadsheet.Cell(), Comment());
        row.AddChild(new Spreadsheet.Cell());

        await Assert.That(Names(row)).IsEqualTo("c #comment c");
    }

    static OpenXmlMiscNode Comment() => new(XmlNodeType.Comment, "<!--text-->");

    static bool HasRepeatedSequence(ParticleConstraint particle, bool repeats)
    {
        if (particle is not CompositeParticle composite)
        {
            return false;
        }

        repeats |= composite.CanOccursMoreThanOne;

        if (repeats && composite.ParticleType == ParticleType.Choice)
        {
            // Everything in it can repeat, and is kept
            return false;
        }

        if (repeats && composite is {ParticleType: ParticleType.Sequence, ChildrenParticles.Length: > 1})
        {
            return true;
        }

        foreach (var child in composite.ChildrenParticles)
        {
            if (HasRepeatedSequence(child, repeats))
            {
                return true;
            }
        }

        return false;
    }

    static string Names(OpenXmlElement parent)
        => string.Join(" ", parent.ChildElements.Select(_ => _.LocalName));
}
