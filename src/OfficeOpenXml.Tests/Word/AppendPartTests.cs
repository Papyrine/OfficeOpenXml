using static AppendHelper;
using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;
using Properties = OfficeOpenXml.ExtendedProperties;
using V = OfficeOpenXml.Vml;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Pictures, charts, embedded files and links come along with the content that shows them.
/// </summary>
public class AppendPartTests
{
    static string Picture(string id, string text = "") =>
        $"""
         <w:p><w:r><w:t>{text}</w:t></w:r><w:r><w:drawing><wp:inline>
           <wp:extent cx="1000" cy="1000"/><wp:docPr id="1" name="Picture"/>
           <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
             <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
               <pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
               <pic:blipFill><a:blip r:embed="{id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
               <pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
             </pic:pic>
           </a:graphicData></a:graphic>
         </wp:inline></w:drawing></w:r></w:p>
         """;

    static void AddPicture(ImagePart part, int size)
    {
        using var stream = new MemoryStream(SamplePng.Create(size, size));
        part.FeedData(stream);
    }

    static byte[] BytesOf(OpenXmlPart part)
    {
        using var stream = part.GetStream();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    [Test]
    public async Task APictureKeepsItsContent()
    {
        // Both have the same id for another picture.
        using var merged = Append(
            Create(Picture("picture"), parts: _ => AddPicture(_.AddImagePart(ImagePartType.Png, "picture"), 3)),
            Create(Picture("picture"), parts: _ => AddPicture(_.AddImagePart(ImagePartType.Png, "picture"), 4)));

        var pictures = merged.Body
            .Descendants<A.Blip>()
            .Select(_ => BytesOf(merged.Main.GetPartById(_.Embed!.Value!)))
            .ToList();
        await Assert.That(pictures.Count).IsEqualTo(2);
        await Assert.That(pictures[0]).IsEquivalentTo(SamplePng.Create(3, 3), CollectionOrdering.Matching);
        await Assert.That(pictures[1]).IsEquivalentTo(SamplePng.Create(4, 4), CollectionOrdering.Matching);
    }

    /// <summary>
    /// An id of a relationship only means something in its own part.
    /// </summary>
    [Test]
    public async Task APictureInAHeaderAndTheBodyIsCopiedOnce()
    {
        var source = Create(
            Picture("inBody") + """<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr>""",
            parts: main =>
            {
                var picture = main.AddImagePart(ImagePartType.Png, "inBody");
                AddPicture(picture, 4);
                var header = main.AddNewPart<HeaderPart>("header");
                header.AddPart(picture, "inHeader");
                header.Header = new(Root("w:hdr", Picture("inHeader")));
            });

        using var merged = Append(Create(Text("Existing")), source);

        var header = merged.Main.HeaderParts.Single();
        var inHeader = header.GetPartById(header.Header!.Descendants<A.Blip>().Single().Embed!.Value!);
        var inBody = merged.Main.GetPartById(merged.Body.Descendants<A.Blip>().Single().Embed!.Value!);
        await Assert.That(inHeader).IsSameReferenceAs(inBody);
        await Assert.That(merged.Main.ImageParts.Count()).IsEqualTo(1);
    }

    [Test]
    public async Task APartThatNothingShowsStaysBehind()
    {
        var source = Create(Text("Added"), parts: _ => AddPicture(_.AddImagePart(ImagePartType.Png, "unused"), 4));

        using var merged = Append(Create(Text("Existing")), source);

        await Assert.That(merged.Main.ImageParts).IsEmpty();
    }

    [Test]
    public async Task LinksKeepWhereTheyGo()
    {
        const string link = """<w:p><w:hyperlink r:id="link"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p>""";

        using var merged = Append(
            Create(link, parts: _ => _.AddHyperlinkRelationship(new("https://example.com/existing"), true, "link")),
            Create(link, parts: _ => _.AddHyperlinkRelationship(new("https://example.com/added"), true, "link")));

        var targets = merged.Body
            .Descendants<W.Hyperlink>()
            .Select(link => merged.Main.HyperlinkRelationships.Single(_ => _.Id == link.Id!.Value).Uri.ToString());
        await Assert.That(targets).IsEquivalentTo(
            ["https://example.com/existing", "https://example.com/added"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// A document can refer to a part that it doesn't have. It must not get that of the other.
    /// </summary>
    [Test]
    public async Task ABrokenReferenceDoesNotShowSomethingElse()
    {
        using var document = WDocument.OpenForAppend(
            Create(Picture("picture"), parts: _ => AddPicture(_.AddImagePart(ImagePartType.Png, "picture"), 3)));
        using (var view = WDocumentView.Open(Create(Picture("picture", "Added"))))
        {
            document.Append(view);
        }

        using var merged = new MergedDocument(document.ToArray());
        var id = merged.Paragraph("Added").Descendants<A.Blip>().Single().Embed!.Value!;
        await Assert.That(merged.Main.TryGetPartById(id, out _)).IsFalse();
    }

    internal const string ChartParagraph =
        """
        <w:p><w:r><w:drawing><wp:inline>
          <wp:extent cx="1000000" cy="1000000"/><wp:docPr id="1" name="Chart"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="chart"/></a:graphicData></a:graphic>
        </wp:inline></w:drawing></w:r></w:p>
        """;

    internal static void AddChart(MainDocumentPart main)
    {
        var chart = main.AddNewPart<ChartPart>("chart");
        using var stream = new MemoryStream([1, 2, 3]);
        chart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx, "workbook").FeedData(stream);
        chart.ChartSpace = new(
            Root(
                "c:chartSpace",
                """
                <c:chart><c:plotArea>
                  <c:barChart><c:barDir val="col"/><c:axId val="1"/><c:axId val="2"/></c:barChart>
                  <c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
                  <c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
                </c:plotArea></c:chart>
                <c:externalData r:id="workbook"/>
                """));
    }

    [Test]
    public async Task AChartKeepsItsWorkbook()
    {
        var document = Create(ChartParagraph, parts: AddChart);

        using var merged = Append(document, document.ToArray());

        var charts = merged.Body
            .Descendants<C.ChartReference>()
            .Select(_ => (ChartPart) merged.Main.GetPartById(_.Id!.Value!))
            .ToList();
        await Assert.That(charts.Distinct().Count()).IsEqualTo(2);
        foreach (var chart in charts)
        {
            var workbook = chart.GetPartById(chart.ChartSpace!.GetFirstChild<C.ExternalData>()!.Id!.Value!);
            await Assert.That(BytesOf(workbook)).IsEquivalentTo(new byte[] {1, 2, 3}, CollectionOrdering.Matching);
        }
    }

    /// <summary>
    /// What a chart leaves out means something else in a document of Office 2007, such as whether it
    /// has its axes.
    /// </summary>
    [Test]
    public async Task AChartOfOffice2007StatesWhatItLeftOut()
    {
        var source = Create(ChartParagraph, parts: AddChart);
        using var stream = new MemoryStream();
        await stream.WriteAsync(source);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            package.AddExtendedFilePropertiesPart().Properties = new(new Properties.ApplicationVersion("12.0000"));
        }

        using var merged = Append(Create(Text("Existing")), stream.ToArray());

        var axis = merged.Main.ChartParts.Single().ChartSpace!.Descendants<C.ValueAxis>().Single();
        await Assert.That(axis.Delete!.Val!.Value).IsFalse();
        await Assert.That(axis.MajorTickMark!.Val!.Value).IsEqualTo(C.TickMarkValues.Outside);
    }

    const string embeddedObject =
        """
        <w:p><w:r><w:object>
          <v:shapetype xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_t75" coordsize="21600,21600"/>
          <v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_i1025" type="#_x0000_t75" style="width:10pt;height:10pt"><v:imagedata r:id="picture"/></v:shape>
          <o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="object"/>
        </w:object></w:r></w:p>
        """;

    /// <summary>
    /// An object finds its picture by the id of the shape. Word starts at the same one in every
    /// document.
    /// </summary>
    [Test]
    public async Task AnEmbeddedObjectKeepsItsFileAndPicture()
    {
        static byte[] Document(byte content) =>
            Create(
                embeddedObject,
                parts: main =>
                {
                    AddPicture(main.AddImagePart(ImagePartType.Png, "picture"), content);
                    using var stream = new MemoryStream([content]);
                    main.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx, "object").FeedData(stream);
                });

        using var merged = Append(Document(3), Document(4));

        var objects = merged.Body.Descendants<W.EmbeddedObject>().ToList();
        await Assert.That(objects.Count).IsEqualTo(2);
        for (var i = 0; i < objects.Count; i++)
        {
            var shape = objects[i].Descendants<V.Shape>().Single();
            var file = objects[i].Descendants<OfficeOpenXml.Vml.Office.OleObject>().Single();
            await Assert.That(file.ShapeId!.Value).IsEqualTo(shape.Id!.Value);
            await Assert.That(shape.Type!.Value).IsEqualTo("#_x0000_t75");
            await Assert.That(BytesOf(merged.Main.GetPartById(file.Id!.Value!)).Single()).IsEqualTo((byte) (3 + i));
            await Assert.That(BytesOf(merged.Main.GetPartById(shape.Descendants<V.ImageData>().Single().RelationshipId!.Value!)))
                .IsEquivalentTo(SamplePng.Create(3 + i, 3 + i), CollectionOrdering.Matching);
        }

        // Word writes what the shapes have in common once, and only finds the standard ones by their id.
        await Assert.That(merged.Body.Descendants<V.Shapetype>().Count()).IsEqualTo(1);
        await Assert.That(objects[0].Descendants<V.Shape>().Single().Id!.Value).IsEqualTo("_x0000_i1025");
        await Assert.That(objects[1].Descendants<V.Shape>().Single().Id!.Value).IsEqualTo("_x0000_i1026");
    }

    /// <summary>
    /// What isn't a standard shape of Word can be something else in each document.
    /// </summary>
    [Test]
    public async Task ACustomTypeOfShapeIsKept()
    {
        static byte[] Document(string path) =>
            Create(
                $"""
                 <w:p><w:r><w:pict>
                   <v:shapetype xmlns:v="urn:schemas-microsoft-com:vml" id="own" coordsize="100,100" path="{path}"/>
                   <v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="one" type="#own" style="width:10pt;height:10pt"/>
                 </w:pict></w:r></w:p>
                 """);

        using var document = WDocument.OpenForAppend(Document("m0,0l1,1e"));
        foreach (var path in (string[]) ["m0,0l2,2e", "m0,0l1,1e"])
        {
            using var view = WDocumentView.Open(Document(path));
            document.Append(view);
        }

        using var merged = new MergedDocument(DocumentAssert.IsValid(document));
        var types = merged.Body.Descendants<V.Shapetype>().ToDictionary(_ => "#" + _.Id!.Value, _ => _.EdgePath!.Value!);
        await Assert.That(merged.Body.Descendants<V.Shape>().Select(_ => types[_.Type!.Value!])).IsEquivalentTo(
            ["m0,0l1,1e", "m0,0l2,2e", "m0,0l1,1e"],
            CollectionOrdering.Matching);
        await Assert.That(types.Count).IsEqualTo(2);
    }

    /// <summary>
    /// Text goes on in the next text box, which a box of VML names in its style.
    /// </summary>
    [Test]
    public async Task LinkedTextBoxesStayLinked()
    {
        const string boxes =
            """
            <w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_s1026" style="width:10pt;height:10pt"><v:textbox style="mso-next-textbox:#_x0000_s1027;mso-fit-shape-to-text:t"><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>
            <w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_s1027" style="width:10pt;height:10pt"><v:textbox><w:txbxContent/></v:textbox></v:shape></w:pict></w:r></w:p>
            """;

        using var document = WDocument.OpenForAppend(Create(boxes));
        using (var view = WDocumentView.Open(Create(boxes)))
        {
            document.Append(view);
        }

        // Word leaves the second box empty, which the schema doesn't allow.
        using var merged = new MergedDocument(document.ToArray());
        var shapes = merged.Body.Descendants<V.Shape>().Select(_ => _.Id!.Value!).ToList();
        await Assert.That(shapes).IsEquivalentTo(
            ["_x0000_s1026", "_x0000_s1027", "_x0000_s1028", "_x0000_s1029"],
            CollectionOrdering.Matching);
        await Assert.That(merged.Body.Descendants<V.TextBox>().Select(_ => _.Style?.Value ?? "")).IsEquivalentTo(
            [
                "mso-next-textbox:#_x0000_s1027;mso-fit-shape-to-text:t",
                "",
                "mso-next-textbox:#_x0000_s1029;mso-fit-shape-to-text:t",
                ""
            ],
            CollectionOrdering.Matching);
    }
}
