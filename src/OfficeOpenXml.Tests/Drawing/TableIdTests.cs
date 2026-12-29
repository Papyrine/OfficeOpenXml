using OfficeOpenXml.Drawing;
using OfficeOpenXml.Office2016.Drawing;

/// <summary>
/// PowerPoint writes an id for each column and row of a table, in an extension. The schema files have both elements, but not
/// that they can be there, so they were unknown.
/// </summary>
public class TableIdTests
{
    /// <summary>
    /// The document was saved by PowerPoint.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.TableIds);
        using var document = PresentationDocument.Open(stream, false);
        var table = document.PresentationPart!.SlideParts.Single().Slide!.Descendants<Table>().Single();

        await Assert.That(table.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var columns = table.TableGrid!.Elements<GridColumn>().Select(_ => _.Descendants<ColIdIdentifier>().Single()).ToList();
        var rows = table.Elements<TableRow>().Select(_ => _.Descendants<RowIdIdentifier>().Single()).ToList();

        await Assert.That(columns.Count).IsEqualTo(2);
        await Assert.That(columns.Select(_ => ((Extension)_.Parent!).Uri!.Value)).All(_ => _ == "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}");
        await Assert.That(rows.Count).IsEqualTo(2);
        await Assert.That(rows.Select(_ => ((Extension)_.Parent!).Uri!.Value)).All(_ => _ == "{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}");
        await Assert.That(columns.Select(_ => _.Val!.Value).Concat(rows.Select(_ => _.Val!.Value)).Distinct().Count()).IsEqualTo(4);
        await Assert.That(table.CloneNode(true).OuterXml).IsEqualTo(table.OuterXml);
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
        using var stream = GetStream(TestFiles.TableIds);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }
}
