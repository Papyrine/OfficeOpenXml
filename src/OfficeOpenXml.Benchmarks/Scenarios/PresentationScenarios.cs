using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Tests;
#if UPSTREAM
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using Drawing = DocumentFormat.OpenXml.Drawing;
#else
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Presentation;
using Drawing = OfficeOpenXml.Drawing;
#endif

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// What apps commonly do with presentations. The existing one has 14 slides.
/// </summary>
[Config(typeof(ComparisonConfig))]
public class PresentationScenarios
{
    byte[] file;

    [GlobalSetup]
    public void Setup() => file = ScenarioFiles.Read(TestAssets.TestDataStorage.V2FxTestFiles.Bvt.O12Typical);

    [Benchmark]
    public int ReadText()
    {
        using var stream = new MemoryStream(file);
        using var document = PresentationDocument.Open(stream, false);
        var length = 0;
        foreach (var text in SlideTexts(document.PresentationPart))
        {
            length += text.Text.Length;
        }

        return length;
    }

    /// <summary>
    /// Fills in a template and saves it.
    /// </summary>
    [Benchmark]
    public long ReplaceText()
    {
        using var stream = ScenarioFiles.ToEditableStream(file);
        using (var document = PresentationDocument.Open(stream, true))
        {
            foreach (var text in SlideTexts(document.PresentationPart))
            {
                text.Text = text.Text.Replace("e", "ee");
            }
        }

        return stream.Length;
    }

    // In the order that they are shown in
    static IEnumerable<Drawing.Text> SlideTexts(PresentationPart presentationPart) =>
        presentationPart.Presentation.SlideIdList
            .Elements<SlideId>()
            .Select(_ => (SlidePart) presentationPart.GetPartById(_.RelationshipId))
            .SelectMany(_ => _.Slide.Descendants<Drawing.Text>());

    [Benchmark]
    public long AddSlide()
    {
        using var stream = ScenarioFiles.ToEditableStream(file);
        using (var document = PresentationDocument.Open(stream, true))
        {
            var presentationPart = document.PresentationPart;
            var slidePart = presentationPart.AddNewPart<SlidePart>();
            slidePart.Slide = BuildSlide("A new slide");
            slidePart.AddPart(presentationPart.SlideMasterParts.First().SlideLayoutParts.First());

            var slideIds = presentationPart.Presentation.SlideIdList;
            slideIds.AppendChild(
                new SlideId
                {
                    Id = slideIds.Elements<SlideId>().Max(_ => _.Id.Value) + 1,
                    RelationshipId = presentationPart.GetIdOfPart(slidePart)
                });
        }

        return stream.Length;
    }

    static Slide BuildSlide(string title) =>
        new(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties
                        {
                            Id = 1,
                            Name = ""
                        },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(),
                    new Shape(
                        new NonVisualShapeProperties(
                            new NonVisualDrawingProperties
                            {
                                Id = 2,
                                Name = "Title"
                            },
                            new NonVisualShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties(
                                new PlaceholderShape
                                {
                                    Type = PlaceholderValues.Title
                                })),
                        new ShapeProperties(),
                        new TextBody(
                            new Drawing.BodyProperties(),
                            new Drawing.Paragraph(
                                new Drawing.Run(
                                    new Drawing.Text(title))))))));
}
