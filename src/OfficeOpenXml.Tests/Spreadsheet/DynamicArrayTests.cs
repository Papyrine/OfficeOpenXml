using OfficeOpenXml.Office2019.Excel.DynamicArray;
using OfficeOpenXml.Spreadsheet;
using ExtensionList = OfficeOpenXml.Spreadsheet.ExtensionList;

/// <summary>
/// A formula that Excel spills has its properties in an extension of the metadata. The schema files have the element, but not
/// that it can be there, so it was unknown.
/// </summary>
public class DynamicArrayTests
{
    const string uri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

    /// <summary>
    /// The document was saved by Excel.
    /// </summary>
    [Test]
    public async Task ReadsWhatExcelWrites()
    {
        using var stream = GetStream(TestFiles.DynamicArray);
        using var document = SpreadsheetDocument.Open(stream, false);
        var metadata = document.WorkbookPart!.CellMetadataPart!.Metadata!;

        await Assert.That(metadata.Descendants<OpenXmlUnknownElement>()).IsEmpty();

        var properties = metadata.Descendants<DynamicArrayProperties>().Single();

        await Assert.That(properties.FDynamic!.Value).IsTrue();
        await Assert.That(properties.FCollapsed!.Value).IsFalse();
        await Assert.That(((Extension)properties.Parent!).Uri!.Value).IsEqualTo(uri);
        await Assert.That(metadata.CloneNode(true).OuterXml).IsEqualTo(metadata.OuterXml);
    }

    [Test]
    public async Task RoundTrips()
    {
        var block = new FutureMetadataBlock(
            new ExtensionList(
                new Extension(
                    new DynamicArrayProperties
                    {
                        FDynamic = true
                    })
                {
                    Uri = uri
                }));

        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(block)).IsEmpty();
        await Assert.That(new FutureMetadataBlock(block.OuterXml).Descendants<DynamicArrayProperties>().Single().FDynamic!.Value).IsTrue();
    }
}
