using OfficeOpenXml.Presentation;
using OfficeOpenXml.Wordprocessing;
using Spreadsheet = OfficeOpenXml.Spreadsheet;

/// <summary>
/// Values that are in the standard, and that Office 16.0 keeps when it opens and saves a file. The schema files don't have
/// them. <c>SchemaCorrections</c> in the generator adds them. Without that, the attributes had no value.
/// </summary>
public class StandardEnumValueTests
{
    const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string excel = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string powerPoint = "http://schemas.openxmlformats.org/presentationml/2006/main";

    [Test]
    public Task AlignmentOfCells() =>
        Check(
            new TableCellProperties($"""<w:tcPr xmlns:w="{word}"><w:vAlign w:val="both"/></w:tcPr>""").TableCellVerticalAlignment!,
            _ => _.Val,
            new()
            {
                Val = TableVerticalAlignmentValues.Both
            },
            TableVerticalAlignmentValues.Both,
            "both");

    [Test]
    public Task PositionOfFootnotes() =>
        Check(
            new FootnoteProperties($"""<w:footnotePr xmlns:w="{word}"><w:pos w:val="docEnd"/></w:footnotePr>""").FootnotePosition!,
            _ => _.Val,
            new()
            {
                Val = FootnotePositionValues.DocumentEnd
            },
            FootnotePositionValues.DocumentEnd,
            "docEnd");

    public static IEnumerable<(string Text, CaptionPositionValues Value)> Positions() =>
    [
        ("left", CaptionPositionValues.Left),
        ("right", CaptionPositionValues.Right),
    ];

    [Test]
    [MethodDataSource(nameof(Positions))]
    public Task PositionOfCaptions(string text, CaptionPositionValues value) =>
        Check(
            new Captions($"""<w:captions xmlns:w="{word}"><w:caption w:name="Figure" w:pos="{text}"/></w:captions>""").GetFirstChild<Caption>()!,
            _ => _.Position,
            new()
            {
                Name = "Figure",
                Position = value
            },
            value,
            text);

    public static IEnumerable<(string Text, Spreadsheet.FormatActionValues Value)> Actions() =>
    [
        ("drill", Spreadsheet.FormatActionValues.Drill),
        ("formula", Spreadsheet.FormatActionValues.Formula),
    ];

    [Test]
    [MethodDataSource(nameof(Actions))]
    public Task FormatsOfPivotTables(string text, Spreadsheet.FormatActionValues value) =>
        Check(
            new Spreadsheet.Format($"""<x:format xmlns:x="{excel}" action="{text}"><x:pivotArea/></x:format>"""),
            _ => _.Action,
            new(new Spreadsheet.PivotArea())
            {
                Action = value
            },
            value,
            text);

    [Test]
    public Task EffectsAfterAnAnimation() =>
        Check(
            new CommonTimeNode($"""<p:cTn xmlns:p="{powerPoint}" masterRel="lastClick"/>"""),
            _ => _.MasterRelation,
            new()
            {
                MasterRelation = TimeNodeMasterRelationValues.LastClick
            },
            TimeNodeMasterRelationValues.LastClick,
            "lastClick");

    /// <summary>
    /// Word shows the text of such a cell at the top.
    /// </summary>
    [Test]
    public async Task ViewsReadBothAsTop()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new(
                $"""
                 <w:document xmlns:w="{word}">
                   <w:body>
                     <w:tbl><w:tr><w:tc><w:tcPr><w:vAlign w:val="both"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>
                   </w:body>
                 </w:document>
                 """);
        }

        using var view = WDocumentView.Open(stream.ToArray());
        var cell = view.Body.Tables.Single().Rows.Single().Cells.Single();

        await Assert.That(cell.Format.VerticalAlignment).IsEqualTo(WVerticalAlignment.Top);
    }

    static async Task Check<TElement, TValue>(TElement read, Func<TElement, EnumValue<TValue>?> get, TElement written, TValue value, string text)
        where TElement : OpenXmlElement
        where TValue : struct, IEnumValue, IEnumValueFactory<TValue>
    {
        await Assert.That(get(read)!.HasValue).IsTrue();
        await Assert.That(get(read)!.Value).IsEqualTo(value);
        await Assert.That(get(read)!.InnerText).IsEqualTo(text);
        await Assert.That(written.OuterXml).Contains($"=\"{text}\"");

        foreach (var element in new[] {read, written})
        {
            await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2007).Validate(element)).IsEmpty();
        }
    }
}
