using OfficeOpenXml.Spreadsheet;

/// <summary>
/// Who can edit a protected range is in a security descriptor, which is an attribute or an element. The schema files
/// only have the attribute, and <c>SchemaCorrections</c> in the generator adds the element. Without that, the element
/// couldn't be read, was lost when the range was cloned, and was reported as invalid.
/// </summary>
/// <remarks>
/// Excel writes the element in a strict workbook, and the attribute in any other, where it also reads the element. The
/// schema allows many elements, but Excel only uses the first (MS-OI29500 2.1.648).
/// </remarks>
public class ProtectedRangeTests
{
    const string descriptor = "O:WDG:WDD:(D;;CC;;;BG)(A;;CC;;;WD)";

    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.StrictProtectedRange);
        using var document = SpreadsheetDocument.Open(stream, false);

        var range = GetRange(document);

        await Assert.That(range.Elements<SecurityDescriptor>().Single().Text).IsEqualTo(descriptor);
        await Assert.That(range.SecurityDescriptor).IsNull();
        await Assert.That(range.Name!.Value).IsEqualTo("Range1");
    }

    [Test]
    public async Task CloneKeepsTheDescriptor()
    {
        using var stream = GetStream(TestFiles.StrictProtectedRange);
        using var document = SpreadsheetDocument.Open(stream, false);

        var range = GetRange(document);
        var clone = (ProtectedRange) range.CloneNode(true);

        await Assert.That(clone.GetFirstChild<SecurityDescriptor>()!.Text).IsEqualTo(descriptor);
        await Assert.That(clone.OuterXml).IsEqualTo(range.OuterXml);
    }

    /// <summary>
    /// Only the worksheet, because the theme of a strict workbook has percentages, which validation reports.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task WorksheetThatExcelSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.StrictProtectedRange);
        using var document = SpreadsheetDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document.WorkbookPart!.WorksheetParts.Single())
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    [Arguments(0)]
    [Arguments(1)]
    [Arguments(2)]
    public async Task AnyNumberOfDescriptorsIsValid(int count)
    {
        var range = CreateRange();
        for (var i = 0; i < count; i++)
        {
            range.AppendChild(new SecurityDescriptor(descriptor));
        }

        await Assert.That(Validate(range)).IsEmpty();
    }

    [Test]
    public async Task OtherElementsAreInvalid()
    {
        var range = CreateRange();
        range.AppendChild(new Formula("1"));

        await Assert.That(Validate(range)).IsEquivalentTo(
            ["Sch_InvalidElementContentExpectingComplex"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// The attribute is what Excel writes in a workbook that isn't strict, so it stays the property.
    /// </summary>
    [Test]
    public async Task PropertyIsTheAttribute()
    {
        var range = CreateRange();
        range.SecurityDescriptor = descriptor;

        await Assert.That(range.GetAttribute("securityDescriptor", "").Value).IsEqualTo(descriptor);
        await Assert.That(range.HasChildren).IsFalse();
        await Assert.That(Validate(range)).IsEmpty();
    }

    static ProtectedRange GetRange(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<ProtectedRange>().Single();

    static ProtectedRange CreateRange() =>
        new()
        {
            Name = "Range1",
            SequenceOfReferences = new(["A1:B2"]),
        };

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
