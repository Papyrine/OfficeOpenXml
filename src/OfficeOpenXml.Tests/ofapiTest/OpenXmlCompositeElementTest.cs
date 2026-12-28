// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;
using CustomProperties = OfficeOpenXml.CustomProperties;
using Drawing = OfficeOpenXml.Drawing;
using ExtendedProperties = OfficeOpenXml.ExtendedProperties;
using Spreadsheet = OfficeOpenXml.Spreadsheet;
using VariantTypes = OfficeOpenXml.VariantTypes;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// This is a test class for OpenXmlCompositeElementTest and is intended
/// to contain all OpenXmlCompositeElementTest Unit Tests
/// </summary>
public class OpenXmlCompositeElementTest
{
    [Test]
    public async Task InnerTextOfNoneOneAndSeveralChildren()
    {
        const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        await Assert.That(new Paragraph().InnerText).IsEqualTo(string.Empty);
        await Assert.That(new Paragraph(new Run()).InnerText).IsEqualTo(string.Empty);
        await Assert.That(new Paragraph(new Run(new Text("one"))).InnerText).IsEqualTo("one");
        await Assert.That(new Paragraph(new Run(new Text("one")), new Run(new Text("two"), new Text("three"))).InnerText).IsEqualTo("onetwothree");

        // Read from XML and not parsed yet, with a comment and an element that isn't known
        var read = new Paragraph($"""<w:p xmlns:w="{main}"><!--comment--><w:r><w:t>one</w:t></w:r><other xmlns="urn:other">two</other></w:p>""");
        var onlyUnknown = new Paragraph($"""<w:p xmlns:w="{main}"><other xmlns="urn:other">two</other></w:p>""");
        var onlyComment = new Paragraph($"""<w:p xmlns:w="{main}"><!--comment--></w:p>""");

        await Assert.That(read.InnerText).IsEqualTo("onetwo");
        await Assert.That(onlyUnknown.InnerText).IsEqualTo("two");
        await Assert.That(onlyComment.InnerText).IsEqualTo(string.Empty);

        // Removing a child leaves one, and adding it again makes two
        var run = new Run(new Text("one"), new Text("two"));
        var last = run.LastChild!;
        last.Remove();

        await Assert.That(run.InnerText).IsEqualTo("one");

        run.Append(last);

        await Assert.That(run.InnerText).IsEqualTo("onetwo");
    }

    /// <summary>
    /// Test the GetElement() / SetElement() in class OpenXmlCompositeElement
    /// </summary>
    [Test]
    public async Task CompositeElementGetSetChildrenTest()
    {
        // test case for OpenXmlCompositeType.OneSequence
        var target = new RunProperties();
        var bold = new Bold();
        target.Bold = bold;

        await Assert.That(target.Bold).IsSameReferenceAs(bold);
        await Assert.That(target.FirstChild).IsSameReferenceAs(bold);

        var italic = new Italic();
        target.AppendChild(italic);
        await Assert.That(target.Bold).IsSameReferenceAs(bold);
        await Assert.That(target.Italic).IsSameReferenceAs(italic);
        await Assert.That(target.LastChild).IsSameReferenceAs(italic);

        var miscNod = new OpenXmlMiscNode(XmlNodeType.Comment, "<!-- my comment --> ");
        target.InsertAfter(miscNod, italic);
        await Assert.That(target.Bold).IsSameReferenceAs(bold);
        await Assert.That(target.Italic).IsSameReferenceAs(italic);
        await Assert.That(target.LastChild).IsSameReferenceAs(miscNod);

        var caps = new Caps();
        target.Caps = caps;
        await Assert.That(target.Bold).IsSameReferenceAs(bold);
        await Assert.That(target.Italic).IsSameReferenceAs(italic);
        await Assert.That(target.Caps).IsSameReferenceAs(caps);
        await Assert.That(target.LastChild).IsSameReferenceAs(miscNod);

        var shadow = new Shadow();
        target.InsertAfter(shadow, miscNod);
        await Assert.That(target.Bold).IsSameReferenceAs(bold);
        await Assert.That(target.Italic).IsSameReferenceAs(italic);
        await Assert.That(target.Caps).IsSameReferenceAs(caps);
        await Assert.That(target.Shadow).IsSameReferenceAs(shadow);
        await Assert.That(target.LastChild).IsSameReferenceAs(shadow);

        // test case for OpenXmlCompositeType.OneChoice
        var fieldChar = new FieldChar();

        var fldData = new FieldData();
        fieldChar.FieldData = fldData;
        await Assert.That(fieldChar.FieldData).IsSameReferenceAs(fldData);

        var ffData = new FormFieldData();
        fieldChar.FormFieldData = ffData;
        await Assert.That(fieldChar.FormFieldData).IsSameReferenceAs(ffData);
        await Assert.That(fieldChar.FieldData).IsNull();

        miscNod = new(XmlNodeType.Comment, "<!-- OpenXmlCompositeType.OneChoice --> ");
        fieldChar.PrependChild(miscNod);
        await Assert.That(fieldChar.FirstChild).IsSameReferenceAs(miscNod);
        await Assert.That(fieldChar.LastChild).IsSameReferenceAs(ffData);
        await Assert.That(fieldChar.FormFieldData).IsSameReferenceAs(ffData);
        await Assert.That(fieldChar.FieldData).IsNull();

        var numChange = new NumberingChange();
        fieldChar.NumberingChange = numChange;
        await Assert.That(fieldChar.FirstChild).IsSameReferenceAs(miscNod);
        await Assert.That(fieldChar.LastChild).IsSameReferenceAs(numChange);
        await Assert.That(fieldChar.NumberingChange).IsSameReferenceAs(numChange);
        await Assert.That(fieldChar.FieldData).IsNull();
    }

    /// <summary>
    /// Test the class factory of GraphicObjectData
    /// The schema for CT_GraphicalObjectData is xsd:any without namespace specified
    /// </summary>
    [Test]
    public async Task GraphicObjectDataTest()
    {
        var outerXml = """<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" >""" +
                       """<wp:inline distT="0" distB="0" distL="0" distR="0">""" +
                       """<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">""" +
                       """<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas">""" +
                       """<lc:lockedCanvas xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas">""" +
                       "<a:sp><a:txSp><a:txBody><a:p><a:r><a:t>Text in drawing.</a:t></a:r></a:p></a:txBody></a:txSp></a:sp>" +
                       "</lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing>";

        var drawing = new W.Drawing(outerXml);

        await Assert.That(drawing.FirstChild).IsTypeOf<OfficeOpenXml.Drawing.Wordprocessing.Inline>();
        await Assert.That(drawing.FirstChild!.FirstChild).IsTypeOf<Drawing.Graphic>();
        await Assert.That(drawing.FirstChild.FirstChild!.FirstChild).IsTypeOf<Drawing.GraphicData>();
        await Assert.That(drawing.FirstChild.FirstChild.FirstChild!.FirstChild).IsTypeOf<Drawing.LockedCanvas.LockedCanvas>();

        var lockedCanvas = drawing.FirstChild.FirstChild.FirstChild.FirstChild as Drawing.LockedCanvas.LockedCanvas;

        await Assert.That(lockedCanvas!.FirstChild!.FirstChild!.FirstChild!.FirstChild!.FirstChild).IsTypeOf<OfficeOpenXml.Drawing.Run>();

        var run = lockedCanvas.FirstChild.FirstChild.FirstChild.FirstChild.FirstChild as OfficeOpenXml.Drawing.Run;

        await Assert.That(run!.Text!.Text).IsEqualTo("Text in drawing.");
        await Assert.That(run.InnerText).IsEqualTo("Text in drawing.");
        await Assert.That(lockedCanvas.InnerText).IsEqualTo("Text in drawing.");
        await Assert.That(drawing.InnerText).IsEqualTo("Text in drawing.");
    }

    /// <summary>
    /// Test the exception case for OpenXmlCompositeElement.ReplaceChild().
    /// </summary>
    [Test]
    public void ReplaceChildExceptionTest() => Assert.ThrowsExactly<InvalidOperationException>(() =>
    {
        var p = new Paragraph();
        var ppr = p.AppendChild(new ParagraphProperties());
        var autoSpace = ppr.AppendChild(new AutoSpaceDE());
        autoSpace.Val = true;

        var autoSpace2 = new AutoSpaceDE
        {
            Val = false
        };

        p.ReplaceChild(autoSpace2, autoSpace);
    });

    /// <summary>
    /// Test the exception case for OpenXmlCompositeElement.RemoveChild().
    /// </summary>
    [Test]
    public void RemoveChildExceptionTest() => Assert.ThrowsExactly<InvalidOperationException>(() =>
    {
        var p = new Paragraph();
        var ppr = p.AppendChild(new ParagraphProperties());
        var autoSpace = ppr.AppendChild(new AutoSpaceDE());
        autoSpace.Val = true;

        p.RemoveChild(autoSpace);
    });

    /// <summary>
    /// Test the bug case for OpenXmlPartRootElement.
    /// </summary>
    [Test]
    public void Bug242463Test()
    {
        var tempFile = Path.GetTempFileName();

        using (var myDoc = WordprocessingDocument.Create(tempFile, WordprocessingDocumentType.Document))
        {
            var mainPart = myDoc.AddMainDocumentPart();

            var xml = """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p w:rsidR="00AB54A4" w:rsidRDefault="00F06412"><w:r><w:t>Hello World</w:t></w:r></w:p><w:sectPr w:rsidR="00AB54A4" w:rsidSect="00801195"><w:pgSz w:w="12240" w:h="15840" /><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0" /><w:cols w:space="720" /><w:docGrid w:linePitch="360" /></w:sectPr></w:body></w:document>""";

            mainPart.Document = new(xml);

            // should no exception
            mainPart.Document.Save();
        }

        File.Delete(tempFile);
    }

    /// <summary>
    /// Test the bug case for OpenXmlPartRootElement.
    /// </summary>
    [Test]
    public async Task Bug225919Test()
    {
        var propertiesXml = """<ap:Properties xmlns:ap="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">""" +
                            "<ap:TitlesOfParts>" +
                            """<vt:vector baseType="lpstr" size="1" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">""" +
                            "<vt:lpstr />" +
                            "</vt:vector>" +
                            "</ap:TitlesOfParts>" +
                            "</ap:Properties>";

        var properties = new ExtendedProperties.Properties();
        var property = properties.AppendChild(new ExtendedProperties.TitlesOfParts());
        property.VTVector = new()
        {
            BaseType = VariantTypes.VectorBaseValues.Lpstr,
            Size = 1
        };
        property.VTVector.AppendChild(new VariantTypes.VTLPSTR());

        await Assert.That(properties.OuterXml).IsEqualTo(propertiesXml);

        propertiesXml = """<op:Properties xmlns:op="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">""" +
                        """<op:property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="crap">""" +
                        """<vt:bool xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">true</vt:bool>""" +
                        "</op:property>" +
                        "</op:Properties>";

        var customProperties = new CustomProperties.Properties();
        var foo = new CustomProperties.CustomDocumentProperty
        {
            Name = "crap",

            // format id is required, i copied this from a Word document.
            FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",

            // property id is required.
            PropertyId = 2,
            VTBool = new("true")
        };
        customProperties.AppendChild(foo);

        await Assert.That(customProperties.OuterXml).IsEqualTo(propertiesXml);

        var clone = customProperties.CloneNode(true);

        await Assert.That(clone.GetAttributes()).IsEmpty();
        await Assert.That(clone.OuterXml).IsEqualTo(propertiesXml);
    }

    [Test]
    public async Task WorksheetElementsAddInRightOrder()
    {
        var ws = new Spreadsheet.Worksheet();

        ws.AppendChild(new Spreadsheet.SheetData());
        ws.SheetViews = new();

        var children = ws.ChildElements.ToList();
        await Assert.That(children).Count().IsEqualTo(2);
        await Assert.That(children[0]).IsTypeOf<Spreadsheet.SheetViews>();
        await Assert.That(children[1]).IsTypeOf<Spreadsheet.SheetData>();
    }

    [Test]
    public async Task AppendOneElement()
    {
        var run = new Run();
        var text = new Text("a");

        run.Append(text);

        await Assert.That(run.LastChild).IsSameReferenceAs(text);
        await Assert.That(text.Parent).IsSameReferenceAs(run);

        // An element or an array that is null adds nothing, as it did when there was only the overload for arrays
        run.Append((OpenXmlElement?) null);
        run.Append((OpenXmlElement[]?) null);

        await Assert.That(run.ChildElements.Count).IsEqualTo(1);
        await Assert.That(() => new Run().Append(text)).Throws<InvalidOperationException>();
    }

    [Test]
    public async Task ChildElementsByIndexFollowEveryChange()
    {
        var body = new Body(Paragraphs("a", "b", "c"));

        await AssertIndexMatchesOrder(body, "a", "b", "c");

        body.AppendChild(TextParagraph("d"));
        await AssertIndexMatchesOrder(body, "a", "b", "c", "d");

        body.PrependChild(TextParagraph("z"));
        await AssertIndexMatchesOrder(body, "z", "a", "b", "c", "d");

        body.InsertAfter(TextParagraph("a2"), body.ChildElements[1]);
        await AssertIndexMatchesOrder(body, "z", "a", "a2", "b", "c", "d");

        body.InsertBefore(TextParagraph("c0"), body.ChildElements[4]);
        await AssertIndexMatchesOrder(body, "z", "a", "a2", "b", "c0", "c", "d");

        body.InsertAt(TextParagraph("m"), 3);
        await AssertIndexMatchesOrder(body, "z", "a", "a2", "m", "b", "c0", "c", "d");

        body.RemoveChild(body.ChildElements[0]);
        body.RemoveChild(body.ChildElements[6]);
        await AssertIndexMatchesOrder(body, "a", "a2", "m", "b", "c0", "c");

        body.ReplaceChild(TextParagraph("r"), body.ChildElements[2]);
        await AssertIndexMatchesOrder(body, "a", "a2", "r", "b", "c0", "c");

        body.Append(TextParagraph("e"), TextParagraph("f"));
        await AssertIndexMatchesOrder(body, "a", "a2", "r", "b", "c0", "c", "e", "f");

        body.ChildElements[7].Remove();
        await AssertIndexMatchesOrder(body, "a", "a2", "r", "b", "c0", "c", "e");

        body.InnerXml = """<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>x</w:t></w:r></w:p>""";
        await AssertIndexMatchesOrder(body, "x");

        body.RemoveAllChildren();
        await AssertIndexMatchesOrder(body);
    }

    [Test]
    public async Task InsertAtChecksTheIndex()
    {
        var body = new Body(Paragraphs("a", "b"));

        await Assert.That(() => body.InsertAt(TextParagraph("c"), -1)).Throws<ArgumentOutOfRangeException>();
        await Assert.That(() => body.InsertAt(TextParagraph("c"), 3)).Throws<ArgumentOutOfRangeException>();

        // The same after the children were read by index, which is when an array of them exists
        await Assert.That(body.ChildElements[1].InnerText).IsEqualTo("b");
        await Assert.That(() => body.InsertAt(TextParagraph("c"), 3)).Throws<ArgumentOutOfRangeException>();

        body.InsertAt(TextParagraph("c"), 2);
        body.InsertAt(TextParagraph("d"), 1);
        await AssertIndexMatchesOrder(body, "a", "d", "b", "c");

        body.InsertAt(TextParagraph("e"), 4);
        body.InsertAt(TextParagraph("f"), 0);
        await AssertIndexMatchesOrder(body, "f", "a", "d", "b", "c", "e");
    }

    [Test]
    public Task ChildElementsByIndexOfUnparsedElement()
    {
        var body = new Body("""<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>x</w:t></w:r></w:p><w:p><w:r><w:t>y</w:t></w:r></w:p></w:body>""");

        return AssertIndexMatchesOrder(body, "x", "y");
    }

    [Test]
    public async Task ChildElementsByIndexFromManyThreads()
    {
        var labels = new string[1_000];

        for (var i = 0; i < labels.Length; i++)
        {
            labels[i] = i.ToString(CultureInfo.InvariantCulture);
        }

        var body = new Body(Paragraphs(labels));
        var mismatches = 0;

        Parallel.For(
            0,
            8,
            _ =>
            {
                var children = body.ChildElements;

                for (var i = labels.Length - 1; i >= 0; i--)
                {
                    if (children[i].InnerText != labels[i])
                    {
                        Interlocked.Increment(ref mismatches);
                    }
                }

                if (children.Count != labels.Length)
                {
                    Interlocked.Increment(ref mismatches);
                }
            });

        await Assert.That(mismatches).IsEqualTo(0);
    }

    static Paragraph TextParagraph(string text) => new(new Run(new Text(text)));

    static OpenXmlElement[] Paragraphs(params string[] texts)
        => Array.ConvertAll(texts, TextParagraph);

    static async Task AssertIndexMatchesOrder(OpenXmlElement parent, params string[] expected)
    {
        var children = parent.ChildElements;

        await Assert.That(children.Count).IsEqualTo(expected.Length);

        for (var i = 0; i < expected.Length; i++)
        {
            await Assert.That(children[i].InnerText).IsEqualTo(expected[i]);
        }

        await Assert.That(() => children[expected.Length]).Throws<ArgumentOutOfRangeException>();
        await Assert.That(() => children[-1]).Throws<ArgumentOutOfRangeException>();
    }
}
