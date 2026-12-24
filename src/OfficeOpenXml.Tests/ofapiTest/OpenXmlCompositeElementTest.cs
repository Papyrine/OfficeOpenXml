// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for OpenXmlCompositeElementTest and is intended
    /// to contain all OpenXmlCompositeElementTest Unit Tests
    /// </summary>
    public class OpenXmlCompositeElementTest
    {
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

            var miscNod = new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, @"<!-- my comment --> ");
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

            miscNod = new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, @"<!-- OpenXmlCompositeType.OneChoice --> ");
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
            var outerXml = "<w:drawing xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" >" +
                              "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
                              "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                              "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas\">" +
                              "<lc:lockedCanvas xmlns:lc=\"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas\">" +
                              "<a:sp><a:txSp><a:txBody><a:p><a:r><a:t>Text in drawing.</a:t></a:r></a:p></a:txBody></a:txSp></a:sp>" +
                              "</lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing>";

            var drawing = new W.Drawing(outerXml);

            await Assert.That(drawing.FirstChild).IsTypeOf<DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>();
            await Assert.That(drawing.FirstChild.FirstChild).IsTypeOf<DocumentFormat.OpenXml.Drawing.Graphic>();
            await Assert.That(drawing.FirstChild.FirstChild.FirstChild).IsTypeOf<DocumentFormat.OpenXml.Drawing.GraphicData>();
            await Assert.That(drawing.FirstChild.FirstChild.FirstChild.FirstChild).IsTypeOf<DocumentFormat.OpenXml.Drawing.LockedCanvas.LockedCanvas>();

            var lockedCanvas = drawing.FirstChild.FirstChild.FirstChild.FirstChild as DocumentFormat.OpenXml.Drawing.LockedCanvas.LockedCanvas;

            await Assert.That(lockedCanvas.FirstChild.FirstChild.FirstChild.FirstChild.FirstChild).IsTypeOf<DocumentFormat.OpenXml.Drawing.Run>();

            var run = lockedCanvas.FirstChild.FirstChild.FirstChild.FirstChild.FirstChild as DocumentFormat.OpenXml.Drawing.Run;

            await Assert.That(run.Text.Text).IsEqualTo("Text in drawing.");
            await Assert.That(run.InnerText).IsEqualTo("Text in drawing.");
            await Assert.That(lockedCanvas.InnerText).IsEqualTo("Text in drawing.");
            await Assert.That(drawing.InnerText).IsEqualTo("Text in drawing.");
        }

        /// <summary>
        /// Test the exception case for OpenXmlCompositeElement.ReplaceChild().
        /// </summary>
        [Test]
        public void ReplaceChildExceptionTest() => Assert.ThrowsExactly<System.InvalidOperationException>(() =>
                                                                {
                                                                    var p = new Paragraph();
                                                                    var ppr = p.AppendChild(new ParagraphProperties());
                                                                    var autoSpace = ppr.AppendChild(new AutoSpaceDE());
                                                                    autoSpace.Val = true;

                                                                    var autoSpace2 = new AutoSpaceDE() { Val = false };

                                                                    p.ReplaceChild(autoSpace2, autoSpace);
                                                                });

        /// <summary>
        /// Test the exception case for OpenXmlCompositeElement.RemoveChild().
        /// </summary>
        [Test]
        public void RemoveChildExceptionTest() => Assert.ThrowsExactly<System.InvalidOperationException>(() =>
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
            var tempFile = System.IO.Path.GetTempFileName();

            using (var myDoc = WordprocessingDocument.Create(tempFile, WordprocessingDocumentType.Document))
            {
                var mainPart = myDoc.AddMainDocumentPart();

                var xml = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p w:rsidR=\"00AB54A4\" w:rsidRDefault=\"00F06412\"><w:r><w:t>Hello World</w:t></w:r></w:p><w:sectPr w:rsidR=\"00AB54A4\" w:rsidSect=\"00801195\"><w:pgSz w:w=\"12240\" w:h=\"15840\" /><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\" /><w:cols w:space=\"720\" /><w:docGrid w:linePitch=\"360\" /></w:sectPr></w:body></w:document>";

                mainPart.Document = new Document(xml);

                // should no exception
                mainPart.Document.Save();
            }

            System.IO.File.Delete(tempFile);
        }

        /// <summary>
        /// Test the bug case for OpenXmlPartRootElement.
        /// </summary>
        [Test]
        public async Task Bug225919Test()
        {
            var propertiesXml = "<ap:Properties xmlns:ap=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">" +
                                        "<ap:TitlesOfParts>" +
                                            "<vt:vector baseType=\"lpstr\" size=\"1\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
                                                "<vt:lpstr />" +
                                            "</vt:vector>" +
                                        "</ap:TitlesOfParts>" +
                                    "</ap:Properties>";

            var properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties();
            var property = properties.AppendChild(new DocumentFormat.OpenXml.ExtendedProperties.TitlesOfParts());
            property.VTVector = new DocumentFormat.OpenXml.VariantTypes.VTVector();
            property.VTVector.BaseType = DocumentFormat.OpenXml.VariantTypes.VectorBaseValues.Lpstr;
            property.VTVector.Size = 1;
            property.VTVector.AppendChild(new DocumentFormat.OpenXml.VariantTypes.VTLPSTR());

            await Assert.That(properties.OuterXml).IsEqualTo(propertiesXml);

            propertiesXml = "<op:Properties xmlns:op=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\">" +
                            "<op:property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"crap\">" +
                            "<vt:bool xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">true</vt:bool>" +
                            "</op:property>" +
                            "</op:Properties>";

            var customProperties = new DocumentFormat.OpenXml.CustomProperties.Properties();
            var foo = new DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty();
            foo.Name = "crap";

            // format id is required, i copied this from a Word document.
            foo.FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

            // property id is required.
            foo.PropertyId = 2;
            foo.VTBool = new DocumentFormat.OpenXml.VariantTypes.VTBool("true");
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
            ws.SheetViews = new Spreadsheet.SheetViews();

            var children = ws.ChildElements.ToList();
            await Assert.That(children).Count().IsEqualTo(2);
            await Assert.That(children[0]).IsTypeOf<Spreadsheet.SheetViews>();
            await Assert.That(children[1]).IsTypeOf<Spreadsheet.SheetData>();
        }
    }
}
