using A = OfficeOpenXml.Drawing;
using Math = OfficeOpenXml.Math;
using OfficeOpenXml.Office2010.Drawing;

/// <summary>
/// PowerPoint has equations in a14:m, whose content the schema files leave out. <c>SchemaCorrections</c> in the
/// generator adds it. The equations couldn't be read, were lost when the element was cloned, and were reported as invalid.
/// </summary>
/// <remarks>
/// MS-ODRAWXML 2.2.5 allows m:oMath or m:oMathPara in a paragraph, and m:mathPr in the properties of a presentation.
/// PowerPoint writes all three, and always one in each a14:m: it joins several equations and leaves out an empty a14:m.
/// </remarks>
public class TextMathTests
{
    const string namespaces =
        """
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        """;

    const string inline = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    const string ownLine = $"<m:oMathPara>{inline}</m:oMathPara>";

    [Test]
    [Arguments(inline)]
    [Arguments(ownLine)]
    public async Task CloneKeepsTheEquation(string equation)
    {
        var paragraph = CreateParagraph(equation);
        var clone = paragraph.CloneNode(true);

        await Assert.That(clone.OuterXml).IsEqualTo(paragraph.OuterXml);
        await Assert.That(clone.Descendants<Math.Text>().Single().Text).IsEqualTo("x");
    }

    [Test]
    public async Task InnerTextHasTheEquation() =>
        await Assert.That(CreateParagraph(inline).InnerText).IsEqualTo("x");

    [Test]
    public async Task ChildrenHaveProperties()
    {
        var math = new TextMath
        {
            OfficeMath = new(new Math.Run(new Math.Text("x")))
        };

        await Assert.That(math.OfficeMath!.InnerText).IsEqualTo("x");
        await Assert.That(math.MathParagraph).IsNull();
        await Assert.That(math.MathProperties).IsNull();
    }

    [Test]
    [Arguments(inline)]
    [Arguments(ownLine)]
    public async Task OneEquationIsValid(string equation) =>
        await Assert.That(Validate(CreateParagraph(equation))).IsEmpty();

    [Test]
    [Arguments("", "Sch_IncompleteContentExpectingComplex")]
    [Arguments(inline + inline, "Sch_UnexpectedElementContentExpectingComplex")]
    [Arguments(inline + ownLine, "Sch_UnexpectedElementContentExpectingComplex")]
    public async Task OtherNumbersOfEquationsAreInvalid(string equations, string error) =>
        await Assert.That(Validate(CreateParagraph(equations))).IsEquivalentTo([error], CollectionOrdering.Matching);

    /// <summary>
    /// Word formats the text of an equation with w:rPr, and PowerPoint with a:rPr.
    /// </summary>
    [Test]
    [Arguments("<w:rPr/>", true)]
    [Arguments("<a:rPr/>", true)]
    [Arguments("<w:rPr/><a:rPr/>", false)]
    public async Task FormatIsOfWordOrOfDrawing(string format, bool valid)
    {
        var equation = $"<m:oMath><m:f><m:fPr><m:ctrlPr>{format}</m:ctrlPr></m:fPr><m:num><m:r><m:rPr/>{format}<m:t>x</m:t></m:r></m:num><m:den/></m:f></m:oMath>";

        // One for the run and one for the fraction
        await Assert.That(Validate(CreateParagraph(equation)).Count()).IsEqualTo(valid ? 0 : 2);
    }

    [Test]
    public async Task FormatIsBeforeTheText()
    {
        var run = new Math.Run(new Math.Text("x"))
        {
            DrawingRunProperties = new()
            {
                Italic = true
            }
        };

        await Assert.That(run.ChildElements.Select(_ => _.GetType()))
            .IsEquivalentTo([typeof(A.RunProperties), typeof(Math.Text)], CollectionOrdering.Matching);
    }

    /// <summary>
    /// The document was saved by PowerPoint, so it shows what PowerPoint writes.
    /// </summary>
    [Test]
    public async Task PowerPointWritesOneChild()
    {
        using var stream = GetStream(TestFiles.Equations);
        using var document = PresentationDocument.Open(stream, false);

        var presentation = document.PresentationPart!;
        var math = presentation.SlideParts.Single().Slide!.Descendants<TextMath>()
            .Concat(presentation.PresentationPropertiesPart!.PresentationProperties!.Descendants<TextMath>());

        await Assert.That(math.Select(_ => _.ChildElements.Single().GetType()))
            .IsEquivalentTo(
                [typeof(Math.OfficeMath), typeof(Math.Paragraph), typeof(Math.MathProperties)],
                CollectionOrdering.Matching);
    }

    [Test]
    public async Task CopiedSlideKeepsItsEquations()
    {
        using var stream = GetStream(TestFiles.Equations);
        using var document = PresentationDocument.Open(stream, false);

        var slide = document.PresentationPart!.SlideParts.Single().Slide!;

        await Assert.That(slide.CloneNode(true).OuterXml).IsEqualTo(slide.OuterXml);
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatPowerPointSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.Equations);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    static A.Paragraph CreateParagraph(string equations) =>
        new($"<a:p {namespaces}><a14:m>{equations}</a14:m></a:p>");

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
