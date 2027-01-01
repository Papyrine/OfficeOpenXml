using OfficeOpenXml.Presentation;
using Spreadsheet = OfficeOpenXml.Spreadsheet;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Where <see cref="OpenXmlCompositeElement.AddChild"/> and the typed properties put a child when the parent also has
/// children that the schema has no position for.
/// </summary>
public class ChildPositionTests
{
    const string alternateContent = "AlternateContent";
    const string comment = "#comment";
    const string unknown = "unknown";

    [Test]
    [Arguments(alternateContent)]
    [Arguments(comment)]
    [Arguments(unknown)]
    public async Task AddChildGoesAfterTheLastChild(string last)
    {
        var worksheet = new Spreadsheet.Worksheet(new Spreadsheet.SheetData(), new Spreadsheet.PageMargins(), Create(last));

        await Assert.That(worksheet.AddChild(new Spreadsheet.TableParts())).IsTrue();
        await Assert.That(Names(worksheet)).IsEqualTo($"sheetData pageMargins {last} tableParts");
    }

    [Test]
    [Arguments(alternateContent)]
    [Arguments(comment)]
    [Arguments(unknown)]
    public async Task PropertyGoesAfterTheLastChild(string last)
    {
        var slide = new Slide(new CommonSlideData(), new ColorMapOverride(), Create(last))
        {
            SlideExtensionList = new()
        };

        await Assert.That(Names(slide)).IsEqualTo($"cSld clrMapOvr {last} extLst");

        // Replaces the one that is already there
        var second = new SlideExtensionList();
        slide.SlideExtensionList = second;

        await Assert.That(Names(slide)).IsEqualTo($"cSld clrMapOvr {last} extLst");
        await Assert.That(slide.LastChild).IsSameReferenceAs(second);

        slide.SlideExtensionList = null;

        await Assert.That(Names(slide)).IsEqualTo($"cSld clrMapOvr {last}");
    }

    [Test]
    [Arguments(alternateContent)]
    [Arguments(comment)]
    [Arguments(unknown)]
    public async Task GoesBeforeTheChildThatBelongsAfterIt(string other)
    {
        var worksheet = new Spreadsheet.Worksheet(new Spreadsheet.SheetData(), Create(other), new Spreadsheet.TableParts(), Create(other));

        worksheet.AddChild(new Spreadsheet.PageMargins());

        await Assert.That(Names(worksheet)).IsEqualTo($"sheetData {other} pageMargins tableParts {other}");

        // Typed, and every child with a position belongs after it
        worksheet.SheetProperties = new();

        await Assert.That(Names(worksheet)).IsEqualTo($"sheetPr sheetData {other} pageMargins tableParts {other}");

        var slide = new Slide(new CommonSlideData(), Create(other), new SlideExtensionList(), Create(other))
        {
            Timing = new()
        };

        await Assert.That(Names(slide)).IsEqualTo($"cSld {other} timing extLst {other}");
    }

    [Test]
    [Arguments(alternateContent)]
    [Arguments(comment)]
    [Arguments(unknown)]
    public async Task GoesFirstWhenEveryOtherBelongsAfterIt(string other)
    {
        var last = new Spreadsheet.Worksheet(new Spreadsheet.PageMargins(), Create(other));
        last.AddChild(new Spreadsheet.SheetData());
        await Assert.That(Names(last)).IsEqualTo($"sheetData pageMargins {other}");

        var first = new Spreadsheet.Worksheet(Create(other), new Spreadsheet.PageMargins());
        first.AddChild(new Spreadsheet.SheetData());
        await Assert.That(Names(first)).IsEqualTo($"sheetData {other} pageMargins");
    }

    [Test]
    [Arguments(alternateContent)]
    [Arguments(comment)]
    [Arguments(unknown)]
    public async Task GoesLastWhenNoOtherHasAPosition(string other)
    {
        var one = new Spreadsheet.Worksheet(Create(other));
        one.AddChild(new Spreadsheet.SheetData());
        await Assert.That(Names(one)).IsEqualTo($"{other} sheetData");

        var two = new Spreadsheet.Worksheet(Create(other), Create(other));
        two.AddChild(new Spreadsheet.SheetData());
        await Assert.That(Names(two)).IsEqualTo($"{other} {other} sheetData");

        var none = new Spreadsheet.Worksheet();
        none.AddChild(new Spreadsheet.SheetData());
        await Assert.That(Names(none)).IsEqualTo("sheetData");
    }

    [Test]
    public async Task GoesAfterSeveralWithoutAPosition()
    {
        var worksheet = new Spreadsheet.Worksheet(Create(comment), new Spreadsheet.SheetData(), Create(alternateContent), Create(comment), Create(unknown));

        worksheet.AddChild(new Spreadsheet.TableParts());
        worksheet.AddChild(new Spreadsheet.PageMargins());

        await Assert.That(Names(worksheet)).IsEqualTo("#comment sheetData AlternateContent #comment unknown pageMargins tableParts");
    }

    /// <summary>
    /// An mc:AlternateContent is at the position of the elements in it, because those are what Office reads.
    /// </summary>
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task AlternateContentHasThePositionOfItsContent(bool knownChoice)
    {
        var slide = new Slide(new CommonSlideData(), Alternate(new Transition(), knownChoice))
        {
            ColorMapOverride = new()
        };

        await Assert.That(Names(slide)).IsEqualTo("cSld clrMapOvr AlternateContent");

        slide.Timing = new();

        await Assert.That(Names(slide)).IsEqualTo("cSld clrMapOvr AlternateContent timing");

        slide.ColorMapOverride = new();

        await Assert.That(Names(slide)).IsEqualTo("cSld clrMapOvr AlternateContent timing");

        var worksheet = new Spreadsheet.Worksheet(new Spreadsheet.SheetData(), Alternate(new Spreadsheet.Controls(), knownChoice));
        worksheet.AddChild(new Spreadsheet.TableParts());
        worksheet.AddChild(new Spreadsheet.Drawing());

        await Assert.That(Names(worksheet)).IsEqualTo("sheetData drawing AlternateContent tableParts");
    }

    [Test]
    public async Task RunPropertiesGoBeforeAlternateContent()
    {
        var one = new W.Run(Alternate(new W.Drawing()))
        {
            RunProperties = new()
        };

        await Assert.That(Names(one)).IsEqualTo("rPr AlternateContent");

        var several = new W.Run(Alternate(new W.Drawing()), Alternate(new W.Picture()), new W.Text())
        {
            RunProperties = new()
        };

        await Assert.That(Names(several)).IsEqualTo("rPr AlternateContent AlternateContent t");

        one.AddChild(new W.Text());

        await Assert.That(Names(one)).IsEqualTo("rPr AlternateContent t");
    }

    /// <summary>
    /// What is in an mc:AlternateContent only counts for the position, and isn't the child itself.
    /// </summary>
    [Test]
    public async Task AlternateContentIsNotReplaced()
    {
        var slide = new Slide(new CommonSlideData(), Alternate(new Transition()), new OfficeOpenXml.Presentation.Timing());

        await Assert.That(slide.Transition).IsNull();

        slide.Transition = null;

        await Assert.That(Names(slide)).IsEqualTo("cSld AlternateContent timing");

        slide.Transition = new();

        await Assert.That(Names(slide)).IsEqualTo("cSld AlternateContent transition timing");
    }

    /// <summary>
    /// The transition of these slides is in an mc:AlternateContent, which is their last child.
    /// </summary>
    [Test]
    public async Task SlidesWithANewerTransition()
    {
        using var stream = GetStream(TestFiles.Morph);
        using var document = PresentationDocument.Open(stream, false);
        var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
        var count = 0;

        foreach (var part in document.PresentationPart!.SlideParts)
        {
            var slide = (Slide) part.Slide!.CloneNode(true);

            if (slide.LastChild is not AlternateContent)
            {
                continue;
            }

            count++;
            var names = Names(slide);

            slide.SlideExtensionList = new();

            await Assert.That(Names(slide)).IsEqualTo($"{names} extLst");

            slide.ColorMapOverride = new(new OfficeOpenXml.Drawing.MasterColorMapping());

            await Assert.That(Names(slide)).IsEqualTo($"{names} extLst");
            await Assert.That(validator.Validate(slide).Select(_ => _.Description)).IsEmpty();
        }

        await Assert.That(count).IsGreaterThan(0);
    }

    static OpenXmlElement Create(string name)
        => name switch
        {
            alternateContent => new AlternateContent(new AlternateContentChoice(Create(unknown))),
            comment => new OpenXmlMiscNode(XmlNodeType.Comment, "<!--text-->"),
            _ => new OpenXmlUnknownElement("x", unknown, "urn:unknown"),
        };

    /// <summary>
    /// Creates an mc:AlternateContent with the element in its mc:Choice and its mc:Fallback, or only in its mc:Fallback.
    /// </summary>
    static AlternateContent Alternate(OpenXmlElement content, bool knownChoice = true)
        => new(
            new AlternateContentChoice(knownChoice ? content.CloneNode(true) : Create(unknown)),
            new AlternateContentFallback(content));

    static string Names(OpenXmlElement parent)
        => string.Join(" ", parent.ChildElements.Select(_ => _.LocalName));
}
