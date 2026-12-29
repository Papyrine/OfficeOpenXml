using OfficeOpenXml.Drawing.Charts;
using Chart2019 = OfficeOpenXml.Office2019.Drawing.Chart;

/// <summary>
/// Office writes an extension in every new chart, for how it shows cells with #N/A. The schema files have the type of the
/// element in the extension for the extension itself. So the element was unknown, and every chart was reported as invalid.
/// They also have a prefix for the value in it, which Office doesn't write.
/// </summary>
/// <remarks>
/// https://github.com/dotnet/Open-XML-SDK/issues/1877 and https://github.com/dotnet/Open-XML-SDK/issues/1218
/// </remarks>
public class ChartExtensionTests
{
    const string uri = "{56B9EC1D-385E-4148-901F-78D8002777C0}";

    /// <summary>
    /// The document was saved by Excel.
    /// </summary>
    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.Chart);
        using var document = SpreadsheetDocument.Open(stream, false);
        var space = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!;

        await Assert.That(space.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var extension = space.GetFirstChild<Chart>()!.ChartExtensionList!.Elements<ChartExtension>().Single();

        await Assert.That(extension.Uri!.Value).IsEqualTo(uri);
        await Assert.That(extension.Elements<Chart2019.DataDisplayOptions16>().Single().BooleanFalse!.Val!.Value).IsTrue();
        await Assert.That(space.CloneNode(true).OuterXml).IsEqualTo(space.OuterXml);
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
        using var stream = GetStream(TestFiles.Chart);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    public async Task RoundTrips()
    {
        var list = new ChartExtensionList(
            new ChartExtension(
                new Chart2019.DataDisplayOptions16(
                    new Chart2019.BooleanFalse
                    {
                        Val = true
                    }))
            {
                Uri = uri
            });

        await Assert.That(Validate(list)).IsEmpty();
        await Assert.That(list.OuterXml).Contains("<c16r3:dispNaAsBlank val=\"1\"");

        var extension = new ChartExtensionList(list.OuterXml).Elements<ChartExtension>().Single();

        await Assert.That(extension.Uri!.Value).IsEqualTo(uri);
        await Assert.That(extension.ChildElements.Single()).IsTypeOf<Chart2019.DataDisplayOptions16>();
    }

    /// <summary>
    /// The standard allows any element, and requires the uri.
    /// </summary>
    [Test]
    public async Task AnyExtensionIsValidWithAUri()
    {
        const string format = """<c:extLst xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:ext{0}><any xmlns="urn:any"/></c:ext></c:extLst>""";

        await Assert.That(Validate(new ChartExtensionList(string.Format(format, " uri=\"x\"")))).IsEmpty();
        await Assert.That(Validate(new ChartExtensionList(string.Format(format, "")))).IsEquivalentTo(["Sch_MissRequiredAttribute"]);
    }

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
