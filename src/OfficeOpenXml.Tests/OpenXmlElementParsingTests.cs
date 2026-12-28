// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Presentation;
using Spreadsheet = OfficeOpenXml.Spreadsheet;

public class OpenXmlElementParsingTests
{
    [Test]
    public async Task ParseXmlWithEmbeddedXml()
    {
        // This test is asserting that an element with embedded Xml can be parsed.
        // This previously crashed with exception System.ObjectDisposedException Cannot read from a closed TextReader.
        const string OuterXml = """<p:cNvPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" id="4" name="[WorkArea]" descr="&lt;?xml version=&quot;1.0&quot; encoding=&quot;utf-16&quot;?&gt;&#xA;&lt;GridTheme xmlns:xsi=&quot;http://www.w3.org/2001/XMLSchema-instance&quot; xmlns:xsd=&quot;http://www.w3.org/2001/XMLSchema&quot;&gt;&#xA;  &lt;GuideLines /&gt;&#xA;  &lt;SubGrids&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;28.3465347&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;42.5196075&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;70.86614&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;888.8652&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;42.5196838&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;151.275589&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;874.691956&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3463&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.307&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;85.03937&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;231.685043&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;165.448822&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;312.094482&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;245.858261&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;392.503937&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;326.267731&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;472.779053&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;406.542847&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;553.1885&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;486.952271&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;633.597961&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;567.361755&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;714.0074&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;647.7712&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3464565&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;794.282532&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3460636&lt;/Top&gt;&#xA;      &lt;Width&gt;14.1732283&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;728.0463&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3460636&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;    &lt;SubGrid&gt;&#xA;      &lt;Left&gt;808.45575&lt;/Left&gt;&#xA;      &lt;Top&gt;28.3460636&lt;/Top&gt;&#xA;      &lt;Width&gt;66.23622&lt;/Width&gt;&#xA;      &lt;Height&gt;483.3071&lt;/Height&gt;&#xA;    &lt;/SubGrid&gt;&#xA;  &lt;/SubGrids&gt;&#xA;  &lt;WorkArea&gt;&#xA;    &lt;Top&gt;28.3460636&lt;/Top&gt;&#xA;    &lt;Left&gt;28.3465347&lt;/Left&gt;&#xA;    &lt;Width&gt;903.0383&lt;/Width&gt;&#xA;    &lt;Height&gt;483.3075&lt;/Height&gt;&#xA;  &lt;/WorkArea&gt;&#xA;  &lt;AspectW&gt;16&lt;/AspectW&gt;&#xA;  &lt;AspectH&gt;9&lt;/AspectH&gt;&#xA;  &lt;Width&gt;960&lt;/Width&gt;&#xA;  &lt;Height&gt;540&lt;/Height&gt;&#xA;  &lt;HGap&gt;10&lt;/HGap&gt;&#xA;  &lt;VGap&gt;10&lt;/VGap&gt;&#xA;  &lt;OfficeVersion&gt;16&lt;/OfficeVersion&gt;&#xA;&lt;/GridTheme&gt;" hidden="1">""";
        var properties = new NonVisualDrawingProperties(OuterXml);
        await Assert.That(properties).IsNotNull();
    }

    [Test]
    public async Task AttributesKeepTheirTextUntilTheValueIsRead()
    {
        var cell = new Spreadsheet.Cell("""<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1"><x:v>3</x:v></x:c>""");
        var entry = cell.ParsedState.Attributes.GetProperty(nameof(Spreadsheet.Cell.CellReference));

        await Assert.That(entry.HasValue).IsTrue();
        await Assert.That(entry.InnerText).IsEqualTo("A1");
        await Assert.That(entry.RawValue).IsTypeOf<string>();
        await Assert.That(cell.GetAttribute("r", "").Value).IsEqualTo("A1");
        await Assert.That(cell.OuterXml).Contains("r=\"A1\"");
        await Assert.That(entry.RawValue).IsTypeOf<string>();

        // Reading the value creates it. Every later read gets the same one, so that it can be changed in place.
        var reference = cell.CellReference;

        await Assert.That(reference!.Value).IsEqualTo("A1");
        await Assert.That(entry.RawValue).IsTypeOf<StringValue>();
        await Assert.That(cell.CellReference).IsSameReferenceAs(reference);

        reference.Value = "B2";

        await Assert.That(cell.CellReference!.Value).IsEqualTo("B2");
        await Assert.That(entry.InnerText).IsEqualTo("B2");
        await Assert.That(cell.OuterXml).Contains("r=\"B2\"");
    }

    [Test]
    public async Task SettingAttributeTextChangesTheValueThatWasRead()
    {
        var cell = new Spreadsheet.Cell("""<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1" />""");
        var reference = cell.CellReference!;

        cell.SetAttribute(new("r", "", "B2"));

        await Assert.That(reference.Value).IsEqualTo("B2");
        await Assert.That(cell.CellReference).IsSameReferenceAs(reference);

        cell.RemoveAttribute("r", "");

        await Assert.That(cell.CellReference).IsNull();
        await Assert.That(cell.HasAttributes).IsFalse();

        // Without a value that was read, the text replaces the text
        cell.SetAttribute(new("r", "", "C3"));
        cell.SetAttribute(new("r", "", "D4"));

        await Assert.That(cell.CellReference!.Value).IsEqualTo("D4");
    }

    [Test]
    public async Task ClonesKeepAttributesThatWereNotRead()
    {
        var cell = new Spreadsheet.Cell("""<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1" s="2" t="s"><x:v>3</x:v></x:c>""");

        // One value is read before cloning, the others aren't
        await Assert.That(cell.StyleIndex!.Value).IsEqualTo(2u);

        var clone = (Spreadsheet.Cell) cell.CloneNode(true);

        await Assert.That(clone.OuterXml).IsEqualTo(cell.OuterXml);
        await Assert.That(clone.CellReference!.Value).IsEqualTo("A1");
        await Assert.That(clone.StyleIndex!.Value).IsEqualTo(2u);
        await Assert.That(clone.StyleIndex).IsNotSameReferenceAs(cell.StyleIndex);
        await Assert.That(clone.DataType!.Value).IsEqualTo(Spreadsheet.CellValues.SharedString);

        clone.CellReference.Value = "B2";

        await Assert.That(cell.CellReference!.Value).IsEqualTo("A1");
    }

    [Test]
    public async Task MetadataIsTheSameAsInTheFeatureCollection()
    {
        // An element gets its metadata without its feature collection, which has to give the same one
        var cell = new Spreadsheet.Cell("""<x:c xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r="A1"><x:v>3</x:v></x:c>""");
        var metadata = cell.Metadata;

        await Assert.That(cell.Features.Get<IElementMetadata>()).IsSameReferenceAs(metadata);
        await Assert.That(cell.CellReference!.Value).IsEqualTo("A1");

        var unread = new Spreadsheet.Cell();

        await Assert.That(unread.Features.Get<IElementMetadata>()).IsSameReferenceAs(unread.Metadata);
        await Assert.That(unread.Metadata).IsSameReferenceAs(metadata);
    }
}
