using OfficeOpenXml.Drawing.Diagrams;
using OfficeOpenXml.Office2019.Drawing.Animation.Model3D;
using OfficeOpenXml.Office2019.Drawing.Diagram11;
using OfficeOpenXml.Office2019.Drawing.Model3D;
using A = OfficeOpenXml.Drawing;
using Diagram12 = OfficeOpenXml.Office2019.Drawing.Diagram12;

/// <summary>
/// The extensions of a SmartArt layout and of a 3D model are a:ext. The schema files have dgm:ext and am3d:ext, which
/// <c>SchemaCorrections</c> in the generator corrects. Without that, what Office writes was read as an unknown element
/// and reported as invalid, and the classes wrote elements that aren't in the standard.
/// </summary>
/// <remarks>
/// The lists are CT_OfficeArtExtensionList in the standard and in MS-ODRAWXML 5.29. Its items are a:ext.
/// </remarks>
public class DrawingExtensionTests
{
    const string main = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Test]
    public async Task ReadsTheLayoutsThatExcelWrites()
    {
        using var stream = GetStream(TestFiles.SmartArtExtensions);
        using var document = SpreadsheetDocument.Open(stream, false);

        var extensions = GetLayouts(document)
            .Select(_ => _.GetFirstChild<DiagramDefinitionExtensionList>()!.Elements<DiagramDefinitionExtension>().Single())
            .ToList();

        await Assert.That(extensions.Select(_ => _.ChildElements.Single().GetType()))
            .IsEquivalentTo([typeof(Diagram12.TextListStyleType), typeof(NumberDiagramInfoList)]);
    }

    /// <summary>
    /// These are in the a:ext of any other list. The schema files have the element, but not that it can be there.
    /// </summary>
    [Test]
    public async Task ReadsTheShapesOfALayoutThatExcelWrites()
    {
        using var stream = GetStream(TestFiles.SmartArtShapes);
        using var document = SpreadsheetDocument.Open(stream, false);
        var layout = GetLayouts(document).Single();

        await Assert.That(layout.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var properties = layout.Descendants<Diagram12.ShapeProperties>().ToList();

        await Assert.That(properties.Count).IsEqualTo(3);
        await Assert.That(properties.Select(_ => _.Parent)).All(_ => _ is A.Extension { Uri.Value: "{B698B0E9-8C71-41B9-8309-B3DCBF30829C}" });
        await Assert.That(properties.Select(_ => _.Parent!.Parent!.Parent)).All(_ => _ is Shape);
        await Assert.That(properties[0].GetFirstChild<A.GradientFill>()!.GradientStopList!.Elements<A.GradientStop>().Count()).IsEqualTo(2);
        await Assert.That(Validate(layout)).IsEmpty();
        await Assert.That(layout.CloneNode(true).OuterXml).IsEqualTo(layout.OuterXml);
    }

    [Test]
    public async Task CloneIsTheSame()
    {
        using var stream = GetStream(TestFiles.SmartArtExtensions);
        using var document = SpreadsheetDocument.Open(stream, false);

        foreach (var layout in GetLayouts(document))
        {
            await Assert.That(layout.CloneNode(true).OuterXml).IsEqualTo(layout.OuterXml);
        }
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatExcelSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.SmartArtExtensions);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    public Task ExtensionOfALayoutRoundTrips() =>
        AssertRoundTrips<DiagramDefinitionExtension>(
            new DiagramDefinitionExtensionList(
                new DiagramDefinitionExtension(new Diagram12.TextListStyleType(new A.Level1ParagraphProperties()))
                {
                    Uri = "{68A01E43-0DF5-4B5B-8FA6-DAF915123BFB}"
                }),
            _ => new DiagramDefinitionExtensionList(_));

    [Test]
    public Task ExtensionOfA3DModelRoundTrips() =>
        AssertRoundTrips<Model3DExtension>(
            new Model3DExtensionList(
                new Model3DExtension(
                    new PosterFrame
                    {
                        AnimId = 0
                    })
                {
                    Uri = "{E9DE012E-A134-456F-84FE-255F9AAD75C6}"
                }),
            _ => new Model3DExtensionList(_));

    /// <summary>
    /// What earlier versions wrote.
    /// </summary>
    [Test]
    public async Task ExtensionInTheNamespaceOfTheListIsInvalid()
    {
        const string diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

        var list = new DiagramDefinitionExtensionList($"""<dgm:extLst xmlns:dgm="{diagram}"><dgm:ext uri="x"/></dgm:extLst>""");

        await Assert.That(list.ChildElements.Single()).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(Validate(list)).IsEquivalentTo(
            ["Sch_InvalidElementContentExpectingComplex"],
            CollectionOrdering.Matching);
    }

    static async Task AssertRoundTrips<TExtension>(OpenXmlElement list, Func<string, OpenXmlElement> read)
        where TExtension : OpenXmlElement
    {
        await Assert.That(list.FirstChild!.NamespaceUri).IsEqualTo(main);
        await Assert.That(list.FirstChild.LocalName).IsEqualTo("ext");
        await Assert.That(Validate(list)).IsEmpty();

        var extension = read(list.OuterXml).Elements<TExtension>().Single();

        await Assert.That(extension.ChildElements.Single().GetType()).IsEqualTo(list.FirstChild.FirstChild!.GetType());
        await Assert.That(extension.GetAttributes()).IsEquivalentTo(list.FirstChild.GetAttributes());
    }

    static IEnumerable<LayoutDefinition> GetLayouts(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.DiagramLayoutDefinitionParts
            .Select(_ => _.LayoutDefinition!);

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
