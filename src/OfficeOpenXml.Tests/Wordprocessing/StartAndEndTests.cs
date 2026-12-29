using OfficeOpenXml.Wordprocessing;

/// <summary>
/// Word writes the alignments left and right as start and end in strict documents, and reads those in any other. The
/// schema files only have them for paragraphs and tabs. <c>SchemaCorrections</c> in the generator adds them for tables and
/// the numbers of lists. Without that, these had no value.
/// </summary>
public class StartAndEndTests
{
    const string transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";

    [Test]
    [Arguments("start", "left")]
    [Arguments("end", "right")]
    [Arguments("center", "center")]
    public async Task NumbersOfLists(string text, string inStrict)
    {
        var read = Read(transitional).GetFirstChild<LevelJustification>()!;
        await Assert.That(read.Val!.HasValue).IsTrue();
        await Assert.That(read.Val.Value).IsEqualTo(new(text));
        await Assert.That(read.Val.InnerText).IsEqualTo(text);

        // The library writes strict documents as transitional ones
        var translated = Read(strict).GetFirstChild<LevelJustification>()!;
        await Assert.That(translated.Val!.Value).IsEqualTo(new(inStrict));

        Level Read(string uri) =>
            new($"""<w:lvl xmlns:w="{uri}"><w:lvlJc w:val="{text}"/></w:lvl>""");
    }

    [Test]
    [Arguments("start")]
    [Arguments("end")]
    public async Task Tables(string text)
    {
        var properties = new TableProperties($"""<w:tblPr xmlns:w="{transitional}"><w:jc w:val="{text}"/></w:tblPr>""");
        var alignment = properties.TableJustification!.Val!;

        await Assert.That(alignment.HasValue).IsTrue();
        await Assert.That(alignment.Value).IsEqualTo(new(text));
        await Assert.That(alignment.InnerText).IsEqualTo(text);
    }

    [Test]
    public async Task AreValid()
    {
        OpenXmlElement[] elements =
        [
            new Justification
            {
                Val = JustificationValues.End
            },
            new LevelJustification
            {
                Val = LevelJustificationValues.End
            },
            new TableJustification
            {
                Val = TableRowAlignmentValues.End
            },
        ];

        foreach (var element in elements)
        {
            await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(element)).IsEmpty().Because(element.GetType().Name);
        }
    }

    [Test]
    [Arguments("left", false)]
    [Arguments("start", false)]
    [Arguments("right", true)]
    [Arguments("end", true)]
    public async Task ViewsReadThemAsLeftAndRight(string text, bool right)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var part = document.AddMainDocumentPart();
            part.AddNewPart<NumberingDefinitionsPart>().Numbering = new(
                $"""
                 <w:numbering xmlns:w="{transitional}">
                   <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:lvlJc w:val="{text}"/></w:lvl></w:abstractNum>
                   <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
                 </w:numbering>
                 """);
            part.Document = new(
                $"""
                 <w:document xmlns:w="{transitional}">
                   <w:body>
                     <w:p><w:pPr><w:tabs><w:tab w:val="{text}" w:pos="720"/></w:tabs><w:jc w:val="{text}"/></w:pPr></w:p>
                     <w:tbl><w:tblPr><w:jc w:val="{text}"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
                   </w:body>
                 </w:document>
                 """);
        }

        using var view = WDocumentView.Open(stream.ToArray());
        var paragraph = view.Body.Paragraphs.First();

        await Assert.That(paragraph.Format.Alignment).IsEqualTo(right ? WParagraphAlignment.Right : WParagraphAlignment.Left);
        await Assert.That(paragraph.Format.TabStops.Single().Alignment).IsEqualTo(right ? WTabAlignment.Right : WTabAlignment.Left);
        await Assert.That(view.Body.Tables.Single().Format.Alignment).IsEqualTo(right ? WTableAlignment.Right : WTableAlignment.Left);
        await Assert.That(view.Numbering.Single().Levels.Single().Alignment).IsEqualTo(right ? WListLevelAlignment.Right : WListLevelAlignment.Left);
    }
}
