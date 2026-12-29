using OfficeOpenXml.Office2010.Word.DrawingCanvas;
using OfficeOpenXml.Office2010.Word.DrawingGroup;
using OfficeOpenXml.Office2010.Word.DrawingShape;
using OfficeOpenXml.Wordprocessing;
using Drawing = OfficeOpenXml.Drawing;

/// <summary>
/// The standard has the shapes, groups and canvases of Word in the namespace of wp, and Word writes them like that in
/// strict documents. In other documents it writes them in its own namespaces, and only those have classes. Shapes with
/// the names of the standard are read as the same classes, where they were unknown elements before.
/// </summary>
public class StandardShapesTests
{
    const string wordDrawing = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    const string word2006 = "http://schemas.microsoft.com/office/word/2006/wordml";

    const string namespaces =
        $"""
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:wp="{wordDrawing}"
        xmlns:wne="{word2006}"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        """;

    [Test]
    public async Task HasClassesForAllOfADocument()
    {
        using var stream = GetStream(TestFiles.StrictShapes);
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.Document!.Body!;

        await Assert.That(body.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        // The text of a shape is in a paragraph of its own
        await Assert.That(body.Descendants<TextBoxInfo2>().Select(_ => _.TextBoxContent!.GetFirstChild<Paragraph>()!.InnerText)).IsEquivalentTo(
            ["alone", "in group", "in inner group", "in canvas", "in group of canvas"],
            CollectionOrdering.Matching);

        await Assert.That(body.Descendants<WordprocessingGroup>().Count()).IsEqualTo(2);
        await Assert.That(body.Descendants<GroupShape>().Count()).IsEqualTo(1);
        await Assert.That(body.Descendants<WordprocessingCanvas>().Count()).IsEqualTo(1);
    }

    /// <summary>
    /// The elements that the document above doesn't have.
    /// </summary>
    [Test]
    [Arguments("<wp:wsp><wp:cNvCnPr/><wp:spPr/><wp:style/><wp:extLst/><wp:linkedTxbx id=\"1\" seq=\"1\"/><wp:bodyPr/></wp:wsp>")]
    [Arguments("<wp:wsp><wp:cNvSpPr/><wp:spPr/><wp:txbx><wp:txbxContent><w:p/></wp:txbxContent><wp:extLst/></wp:txbx><wp:bodyPr/></wp:wsp>")]
    [Arguments("<wp:wgp><wp:cNvGrpSpPr/><wp:grpSpPr/><wp:graphicFrame><wp:cNvPr id=\"1\" name=\"\"/><wp:cNvFrPr/><wp:xfrm/><a:graphic/></wp:graphicFrame><wp:extLst/></wp:wgp>")]
    [Arguments("<wp:wpc><wp:graphicFrame><wp:cNvPr id=\"1\" name=\"\"/><wp:cNvFrPr/><wp:xfrm/><a:graphic/><wp:extLst/></wp:graphicFrame><wp:extLst/></wp:wpc>")]
    [Arguments("<wp:wpc><wp:contentPart r:id=\"rId1\"><wp:nvContentPartPr><wp:cNvPr id=\"1\" name=\"\"/><wp:cNvContentPartPr/></wp:nvContentPartPr><wp:xfrm/><wp:extLst/></wp:contentPart></wp:wpc>")]
    public async Task HasClassesForEveryElement(string xml)
    {
        var graphic = Graphic(xml);

        await Assert.That(graphic.Descendants<OpenXmlUnknownElement>().Select(_ => _.LocalName)).IsEmpty();
        await Assert.That(graphic.Descendants().Select(_ => _.LocalName)).IsEquivalentTo(
            XElement.Parse($"<graphic {namespaces}>{xml}</graphic>").Descendants().Select(_ => _.Name.LocalName),
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task ReadsAttributes()
    {
        var graphic = Graphic("<wp:wsp normalEastAsianFlow=\"1\"><wp:cNvSpPr txBox=\"1\"/><wp:spPr/><wp:txbx id=\"5\"><wne:txbxContent/></wp:txbx><wp:bodyPr/></wp:wsp>");
        var shape = graphic.GetFirstChild<WordprocessingShape>()!;

        await Assert.That(shape.NormalEastAsianFlow!.Value).IsTrue();
        await Assert.That(shape.GetFirstChild<NonVisualDrawingShapeProperties>()!.TextBox!.Value).IsTrue();
        await Assert.That(shape.GetFirstChild<TextBoxInfo2>()!.Id!.Value).IsEqualTo((ushort) 5);
    }

    /// <summary>
    /// In other places the names mean nothing, so the elements are still unknown.
    /// </summary>
    [Test]
    public async Task OtherElementsStayUnknown()
    {
        var paragraph = new Paragraph($"<w:p {namespaces}><wp:wsp/><wne:txbxContent/><wp:txbxContent/></w:p>");
        await Assert.That(paragraph.ChildElements.All(_ => _ is OpenXmlUnknownElement)).IsTrue();

        var shape = Graphic("<wp:wsp><wp:wsp/><wp:other/><wne:spPr/></wp:wsp>").FirstChild!;
        await Assert.That(shape).IsTypeOf<WordprocessingShape>();
        await Assert.That(shape.ChildElements.All(_ => _ is OpenXmlUnknownElement)).IsTrue();
    }

    /// <summary>
    /// The library saves strict documents as transitional ones, and Word's names are the ones for those. None of the
    /// others can be left, because a parent with Word's name can't have a child with the name of the standard.
    /// </summary>
    [Test]
    public async Task AreSavedWithTheNamesOfWord()
    {
        using var stream = GetStream(TestFiles.StrictShapes, true);

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.MainDocumentPart!.Document!.Body!.PrependChild(new Paragraph());
        }

        using var saved = WordprocessingDocument.Open(stream, false);
        using var part = saved.MainDocumentPart!.GetStream();

        await Assert.That(XDocument.Load(part)
            .Descendants()
            .Select(_ => _.Name)
            .Where(_ => _.NamespaceName is wordDrawing or word2006)
            .Select(_ => _.LocalName)
            .Distinct()).IsEquivalentTo(
            ["inline", "extent", "effectExtent", "docPr", "cNvGraphicFramePr"]);
    }

    [Test]
    public async Task ReaderHasTheSameClasses()
    {
        using var stream = GetStream(TestFiles.StrictShapes);
        using var document = WordprocessingDocument.Open(stream, false);
        using var reader = OpenXmlReader.Create(document.MainDocumentPart!);

        var types = new List<Type>();

        while (reader.Read())
        {
            if (reader.IsStartElement)
            {
                types.Add(reader.ElementType);
            }
        }

        await Assert.That(types).DoesNotContain(typeof(OpenXmlUnknownElement));
        await Assert.That(types.Count(_ => _ == typeof(WordprocessingShape))).IsEqualTo(5);
        await Assert.That(types.Count(_ => _ == typeof(TextBoxContent))).IsEqualTo(5);
    }

    [Test]
    public async Task ShapesAreValid()
    {
        using var stream = GetStream(TestFiles.StrictShapes);
        using var document = WordprocessingDocument.Open(stream, false);

        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document.MainDocumentPart!)
            .Select(_ => _.Description)).IsEmpty();
    }

    static Drawing.GraphicData Graphic(string xml) =>
        new($"<a:graphicData uri=\"\" {namespaces}>{xml}</a:graphicData>");
}
