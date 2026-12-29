using OfficeOpenXml.Drawing;
using OfficeOpenXml.Office2016.Drawing.ChartDrawing;
using OfficeOpenXml.Office2019.Drawing.Model3D;

/// <summary>
/// Any element can be in a:graphicData, and the ones in the list of the schema files are read as their class. That list
/// doesn't have the charts that Office 2016 added or 3D models, which <c>SchemaCorrections</c> in the generator adds.
/// Without that, they were read as unknown elements.
/// </summary>
public class GraphicDataTests
{
    [Test]
    public async Task ReadsTheChartsOfWord()
    {
        using var stream = GetStream(TestFiles.Of16_01_docx);
        using var document = WordprocessingDocument.Open(stream, false);

        var part = document.MainDocumentPart!;
        var chart = part.Document!.Descendants<GraphicData>().SelectMany(_ => _.Elements<RelId>()).Single();

        await Assert.That(part.GetPartById(chart.Id!.Value!)).IsTypeOf<ExtendedChartPart>();
        await Assert.That(chart.CloneNode(true).OuterXml).IsEqualTo(chart.OuterXml);
    }

    [Test]
    public async Task ReadsTheChartsOfPowerPoint()
    {
        using var stream = GetStream(TestFiles.Of16_01_pptx);
        using var document = PresentationDocument.Open(stream, false);

        var part = document.PresentationPart!.SlideParts.Single();
        var chart = part.Slide!.Descendants<GraphicData>().SelectMany(_ => _.Elements<RelId>()).Single();

        await Assert.That(part.GetPartById(chart.Id!.Value!)).IsTypeOf<ExtendedChartPart>();
    }

    [Test]
    [Arguments(TestFiles._3DTestDash)]
    [Arguments(TestFiles._3DTestDot)]
    public async Task Reads3DModels(string name)
    {
        using var stream = GetStream(name);
        using var document = PresentationDocument.Open(stream, false);

        var part = document.PresentationPart!.SlideParts.Single();
        var model = part.Slide!.Descendants<GraphicData>().SelectMany(_ => _.Elements<Model3D>()).Single();

        await Assert.That(part.GetPartById(model.Embed!.Value!)).IsTypeOf<Model3DReferenceRelationshipPart>();
        await Assert.That(model.Model3DCamera).IsNotNull();
        await Assert.That(model.Descendants<OpenXmlUnknownElement>()).IsEmpty();
        await Assert.That(model.CloneNode(true).OuterXml).IsEqualTo(model.OuterXml);
    }

    [Test]
    public async Task ReadsWhatItWrites()
    {
        var data = new GraphicData(
            new RelId
            {
                Id = "rId1"
            })
        {
            Uri = "http://schemas.microsoft.com/office/drawing/2014/chartex"
        };

        var read = new GraphicData(data.OuterXml);

        await Assert.That(read.Elements<RelId>().Single().Id!.Value).IsEqualTo("rId1");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(read)).IsEmpty();
    }
}
