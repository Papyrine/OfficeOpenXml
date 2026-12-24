// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class BugRegressionTest : OpenXmlDomTestBase
    {
        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug743591(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            // <xsd:complexType name="CT_ColorScale">
            //  <xsd:sequence>
            //    <xsd:element name="cfvo" type="CT_Cfvo" minOccurs="2" maxOccurs="unbounded">
            //    <xsd:element name="color" type="x:CT_Color" minOccurs="2" maxOccurs="unbounded">
            //  </xsd:sequence>
            // </xsd:complexType>
            var colorScale = new DocumentFormat.OpenXml.Spreadsheet.ColorScale(
"<x:colorScale xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
"    <x:cfvo type=\"min\" val=\"0\" />" +
"    <x:color theme=\"4\" />" +
"    <x:color theme=\"6\" />" +
"</x:colorScale>");

            var results = validator.Validate(colorScale);
            await Assert.That(results).HasSingleItem();
            await Assert.That(results.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(results.First().Description).EndsWith(":cfvo>.");

            colorScale.PrependChild(new DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObject() { Type = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Min });
            results = validator.Validate(colorScale);
            await Assert.That(results).IsEmpty();

            colorScale.PrependChild(new DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObject() { Type = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Max });
            results = validator.Validate(colorScale);
            await Assert.That(results).IsEmpty();

            colorScale.LastChild.Remove();
            results = validator.Validate(colorScale);
            await Assert.That(results).HasSingleItem();
            await Assert.That(results.First().Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(results.First().Description).EndsWith(":color>.");

            colorScale.Append(new DocumentFormat.OpenXml.Spreadsheet.Color());
            colorScale.Append(new DocumentFormat.OpenXml.Spreadsheet.Color());
            results = validator.Validate(colorScale);
            await Assert.That(results).IsEmpty();
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug704004(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            // <w:p>
            //    <ve:AlternateContent />
            //    <w:r>
            //        <w:t>Acb</w:t>
            //        <w:rPr>
            //            <w:rFonts w:hint="eastAsia"/>
            //        </w:rPr>
            //    </w:r>
            // </w:p>
            var p = new Paragraph();
            var acb = p.AppendChild(new AlternateContent());

            // one error, w:rPr should before the w:t
            p.AppendChild(new Run(
                new DocumentFormat.OpenXml.Wordprocessing.Text() { Text = "Acb" },
                new RunProperties(new RunFonts() { Hint = FontTypeHintValues.EastAsia })));

            // an empty "AlternateContent"
            var errors = validator.Validate(p); // should no hang, no OOM

            var items = errors.OrderBy(e => e.Id).ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(items[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(items[0].Node).IsSameReferenceAs(p.FirstChild);
            await Assert.That(items[1].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(items[1].RelatedNode).IsSameReferenceAs(p.FirstChild.NextSibling().FirstChild.NextSibling());

            // append an empty "Choice"
            p.AddNamespaceDeclaration("w14", "http://w14");
            acb.AppendChild(new AlternateContentChoice() { Requires = "w14" });
            errors = validator.Validate(p); // should no hang, no OOM
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.ElementAt(0).RelatedNode).IsSameReferenceAs(p.FirstChild.NextSibling().FirstChild.NextSibling());

            // append an empty "Fallback"
            acb.AppendChild(new AlternateContentFallback());
            errors = validator.Validate(p); // should no hang, no OOM
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.ElementAt(0).RelatedNode).IsSameReferenceAs(p.FirstChild.NextSibling().FirstChild.NextSibling());
        }

        [Test]
        [Arguments(FileFormatVersions.Office2010)]
        [Arguments(FileFormatVersions.Office2013)]
        [Arguments(FileFormatVersions.Office2016)]
        public async Task Bug583585_NotRequired(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Presentation.ModificationVerifier();
            element.SaltData = "8fkqu/A/6B1OQrRX1Vb3oQ";

            var errors = validator.Validate(element);

            var items = errors.OrderBy(t => t.Description).ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'saltData' has invalid value '8fkqu/A/6B1OQrRX1Vb3oQ'. The string '8fkqu/A/6B1OQrRX1Vb3oQ' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");
            await Assert.That(items[0].Node).IsSameReferenceAs(element);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug583585(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Presentation.ModificationVerifier();
            element.SaltData = "8fkqu/A/6B1OQrRX1Vb3oQ";

            var errors = validator.Validate(element);

            var items = errors.OrderBy(t => t.Description).ToList();
            await Assert.That(items).Count().IsEqualTo(7);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'saltData' has invalid value '8fkqu/A/6B1OQrRX1Vb3oQ'. The string '8fkqu/A/6B1OQrRX1Vb3oQ' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");
            await Assert.That(items[0].Node).IsSameReferenceAs(element);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[1].Description).IsEqualTo("The required attribute 'cryptAlgorithmClass' is missing.");
            await Assert.That(items[1].Node).IsSameReferenceAs(element);
            await Assert.That(items[1].RelatedNode).IsNull();
            await Assert.That(items[1].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[1].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[1].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[2].Description).IsEqualTo("The required attribute 'cryptAlgorithmSid' is missing.");
            await Assert.That(items[2].Node).IsSameReferenceAs(element);
            await Assert.That(items[2].RelatedNode).IsNull();
            await Assert.That(items[2].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[2].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[2].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[3].Description).IsEqualTo("The required attribute 'cryptAlgorithmType' is missing.");
            await Assert.That(items[3].Node).IsSameReferenceAs(element);
            await Assert.That(items[3].RelatedNode).IsNull();
            await Assert.That(items[3].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[3].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[3].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[4].Description).IsEqualTo("The required attribute 'cryptProviderType' is missing.");
            await Assert.That(items[4].Node).IsSameReferenceAs(element);
            await Assert.That(items[4].RelatedNode).IsNull();
            await Assert.That(items[4].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[4].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[4].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[5].Description).IsEqualTo("The required attribute 'hashData' is missing.");
            await Assert.That(items[5].Node).IsSameReferenceAs(element);
            await Assert.That(items[5].RelatedNode).IsNull();
            await Assert.That(items[5].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[5].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[5].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
            await Assert.That(items[6].Description).IsEqualTo("The required attribute 'spinCount' is missing.");
            await Assert.That(items[6].Node).IsSameReferenceAs(element);
            await Assert.That(items[6].RelatedNode).IsNull();
            await Assert.That(items[6].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[6].Id).IsEqualTo("Sch_MissRequiredAttribute");
            await Assert.That(items[6].Path.XPath).IsEqualTo("/p:modifyVerifier[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug669663(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var framePr = new FrameProperties();
            framePr.Height = 32767;

            var errors = validator.Validate(framePr);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug663834(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var st = new StatusText();
            st.Val = "111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111";

            var errors = validator.Validate(st);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value '111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111111'. The actual length according to data type 'string' is greater than the MaxLength value. The length must be smaller than or equal to 140.");
            await Assert.That(items[0].Node).IsSameReferenceAs(st);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:statusText[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug663841(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var cn = new DocumentFormat.OpenXml.Office2010.Ink.ContextNode() { Type = "root" };

            cn.RotatedBoundingBox = new ListValue<StringValue>();
            cn.RotatedBoundingBox.Items.Add("aaa");
            cn.RotatedBoundingBox.Items.Add("bbb");

            var errors = validator.Validate(cn);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'rotatedBoundingBox' has invalid value 'aaa bbb'.");
            await Assert.That(items[0].Node).IsSameReferenceAs(cn);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/msink:context[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug662650_2007(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var spsm = new StylePaneSortMethods();
            spsm.Val = new StringValue();
            spsm.Val.Value = "aaaaaa";

            var errors = validator.Validate(spsm);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'aaaaaa'. The actual length according to data type 'hexBinary' is not equal to the specified length. The expected length is 2.");
            await Assert.That(items[0].Node).IsSameReferenceAs(spsm);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:stylePaneSortMethod[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2010)]
        [Arguments(FileFormatVersions.Office2013)]
        [Arguments(FileFormatVersions.Office2016)]
        public async Task Bug662650(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var spsm = new StylePaneSortMethods();
            spsm.Val = new StringValue();
            spsm.Val.Value = "aaaaaa";

            var errors = validator.Validate(spsm);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'aaaaaa'. The Enumeration constraint failed.");
            await Assert.That(items[0].Node).IsSameReferenceAs(spsm);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:stylePaneSortMethod[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2010)]
        public async Task Bug662644(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var fp = new DocumentFormat.OpenXml.Office2010.Excel.FormControlProperties();

            var errors = validator.Validate(fp);
            await Assert.That(errors).IsEmpty();

            fp.AppendChild(new DocumentFormat.OpenXml.Office2010.Excel.BorderColor());
            errors = validator.Validate(fp);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug643538(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Spreadsheet.OleObject() { ShapeId = 1 };

            // the EmbeddedObjectProperties is only valid in Office2010.
            element.EmbeddedObjectProperties = new DocumentFormat.OpenXml.Spreadsheet.EmbeddedObjectProperties();

            // In Office2007, the OleObject has no children.
            var errors = validator.Validate(element);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(element);
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");

            // Office2010, no error on OleObject, but an error on EmbeddedObjectProperties.
            var o14Validator = new OpenXmlValidator(FileFormatVersions.Office2010);
            errors = o14Validator.Validate(element);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(element.EmbeddedObjectProperties);
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug319778(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Drawing.Wordprocessing.WrapSquare();

            element.WrapText = DocumentFormat.OpenXml.Drawing.Wordprocessing.WrapTextValues.Left;
            element.DistanceFromLeft = new UInt32Value();
            element.DistanceFromLeft.InnerText = "Foo";

            var errors = validator.Validate(element);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(element);
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(errors.First().Description).IsEqualTo("The attribute 'distL' has invalid value 'Foo'. The string 'Foo' is not a valid 'UInt32' value.");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug448264(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var tcmd = new TableCellMarginDefault();
            tcmd.AppendChild(new TopMargin());
            var errorChild = tcmd.AppendChild(new LeftMargin()); // LeftMargin is wrong element, it should be TableCellLeftMargin, but the two element has same element tag.

            var errors = validator.Validate(tcmd);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(tcmd);
            await Assert.That(errors.First().RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_InvalidElementContentWrongType");
            await Assert.That(errors.First().Description).IsEqualTo("The element has child element 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:left' of invalid type 'LeftMargin'.");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug514988(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var paragraph = new Paragraph();
            paragraph.RsidParagraphAddition = new HexBinaryValue();
            var rsidR = paragraph.GetAttribute("rsidR", paragraph.NamespaceUri);
            var newattr = new OpenXmlAttribute(rsidR.LocalName, rsidR.NamespaceUri, "0102");
            paragraph.SetAttribute(newattr);
            var errors = new OpenXmlValidator().Validate(paragraph);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(errors.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(errors.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:rsidR' has invalid value '0102'. The actual length according to data type 'hexBinary' is not equal to the specified length. The expected length is 4.");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug423988(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var shape = new DocumentFormat.OpenXml.Drawing.Spreadsheet.Shape();
            shape.TextBody = new DocumentFormat.OpenXml.Drawing.Spreadsheet.TextBody();
            var errors = validator.Validate(shape);

            var items = errors.OrderBy(t => t.Id).ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(items[0].Node).IsSameReferenceAs(shape.TextBody);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/xdr:sp[1]/xdr:txBody[1]");
            await Assert.That(items[1].Node).IsSameReferenceAs(shape);
            await Assert.That(items[1].RelatedNode).IsSameReferenceAs(shape.TextBody);
            await Assert.That(items[1].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[1].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(items[1].Path.XPath).IsEqualTo("/xdr:sp[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug429396(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var docsecurity = new DocumentFormat.OpenXml.ExtendedProperties.DocumentSecurity();

            var errors = validator.Validate(docsecurity);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties:DocSecurity' has invalid value ''. The text value cannot be empty.");
            await Assert.That(items[0].Node).IsSameReferenceAs(docsecurity);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/ap:DocSecurity[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug425476(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new Shading() { Color = "invalid union value", Val = ShadingPatternValues.Percent10 };
            var errors = validator.Validate(element);

            var items = errors.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Description).IsEqualTo("The 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:color' attribute is invalid - The value 'invalid union value' is not valid according to any of the memberTypes of the union.");
            await Assert.That(items[0].Node).IsSameReferenceAs(element);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:shd[1]");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug412116(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var tl = new DocumentFormat.OpenXml.Drawing.Charts.Trendline();
            tl.AppendChild(new DocumentFormat.OpenXml.Drawing.Diagrams.ShapeProperties());
            var errors = validator.Validate(tl);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(tl);
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug345436(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var p = new Paragraph(new DocumentFormat.OpenXml.Wordprocessing.SectionProperties());
            var errors = validator.Validate(p);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Node).IsSameReferenceAs(p);
            await Assert.That(errors.First().Description).EndsWith("List of possible elements expected: <http://schemas.openxmlformats.org/wordprocessingml/2006/main:pPr>.");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug403545(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var lvl = new Level() { LevelIndex = 0 };
            lvl.AppendChild(new StartNumberingValue() { Val = 1 });
            lvl.AddNamespaceDeclaration("O15", "http://O15.com");
            var ac = lvl.AppendChild(new AlternateContent(new AlternateContentChoice() { Requires = "O15" }, new AlternateContentFallback()));
            var errors = validator.Validate(lvl);
            await Assert.That(errors).IsEmpty();
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug424104(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            // change <xsd:any > to <xsd:any minOccurs=0 in CT_OfficeArtExtension"
            var ext = new DocumentFormat.OpenXml.Drawing.Extension() { Uri = "test" };
            var errors = validator.Validate(ext);
            await Assert.That(errors).IsEmpty();

            // CT_Extension in PPT, <xsd:any > without minOccurs
            var pext = new DocumentFormat.OpenXml.Presentation.Extension();
            pext.Uri = "http://www.live.com";
            errors = validator.Validate(pext);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Description).EndsWith("any element in namespace '##any'.");
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug423974(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Drawing.Spreadsheet.Shape();
            var errors = validator.Validate(element);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Description.LastIndexOf(" List of possible elements expected:")).IsEqualTo("The element has incomplete content.".Length);
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        public async Task Bug423998(FileFormatVersions version)
        {
            var validator = new OpenXmlValidator(version);

            var element = new DocumentFormat.OpenXml.Drawing.Spreadsheet.Shape();
            var errors = validator.Validate(element);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors.First().Description.LastIndexOf(" List of possible elements expected:")).IsEqualTo("The element has incomplete content.".Length);

            element.AppendChild(new DocumentFormat.OpenXml.Drawing.Spreadsheet.TextBody());
            var errors2 = validator.Validate(element);
            await Assert.That(errors2.Count()).IsEqualTo(2);

            var message1 = errors.First().Description;
            var list1 = message1.Substring(message1.IndexOf("List of possible elements expected:"));

            var message2 = errors.First().Description;
            var list2 = message2.Substring(message2.IndexOf("List of possible elements expected:"));

            await Assert.That(list2).IsEqualTo(list1);
        }

        [Test]
        public async Task Bug448241()
        {
            var tablecellmar = new DocumentFormat.OpenXml.Wordprocessing.TableCellMarginDefault();
            var wrongChild = tablecellmar.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.LeftMargin());
            var leftmar = tablecellmar.TableCellLeftMargin;

            // should be null, as the correct child should be TableCellLeftMargin
            await Assert.That(leftmar).IsNull();

            tablecellmar.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.BottomMargin());
            await Assert.That(leftmar).IsNull();

            // **** Set a correct left.
            var correctChild = tablecellmar.TableCellLeftMargin = new TableCellLeftMargin();
            await Assert.That(tablecellmar.TableCellLeftMargin).IsNotNull();
            await Assert.That(tablecellmar.BottomMargin).IsSameReferenceAs(tablecellmar.LastChild);

            // the wrong child should still be there.
            await Assert.That(tablecellmar).Contains(wrongChild);

            // **** Top, wrong, correctLeft, Bottom
            tablecellmar.TopMargin = new TopMargin();
            await Assert.That(tablecellmar.TableCellLeftMargin).IsNotNull();
            await Assert.That(tablecellmar.BottomMargin).IsSameReferenceAs(tablecellmar.LastChild);
            await Assert.That(tablecellmar.TopMargin).IsSameReferenceAs(tablecellmar.FirstChild);

            // the wrong child should still be there.
            await Assert.That(tablecellmar).Contains(wrongChild);

            // **** Top, wrong, Bottom
            tablecellmar.RemoveChild(correctChild);
            await Assert.That(tablecellmar.TableCellLeftMargin).IsNull();
            await Assert.That(tablecellmar.BottomMargin).IsSameReferenceAs(tablecellmar.LastChild);
            await Assert.That(tablecellmar.TopMargin).IsSameReferenceAs(tablecellmar.FirstChild);

            // the wrong child should still be there.
            await Assert.That(tablecellmar.FirstChild.NextSibling()).IsSameReferenceAs(wrongChild);

            // =========== case for xsd:choice ==============
            var shapeTaget = new DocumentFormat.OpenXml.Presentation.ShapeTarget();
            var wrongBg = shapeTaget.AppendChild(new DocumentFormat.OpenXml.Presentation.Background());

            await Assert.That(shapeTaget.BackgroundAnimation).IsNull();

            // **** set a correct one.
            var correctBg = shapeTaget.BackgroundAnimation = new DocumentFormat.OpenXml.Presentation.BackgroundAnimation();

            await Assert.That(shapeTaget.ChildElements.Count).IsEqualTo(2);
            await Assert.That(shapeTaget.BackgroundAnimation).IsSameReferenceAs(correctBg);
        }

        [Test]
        public async Task Bug396358()
        {
            using (var stream = GetStream(TestFiles.Mailmerge, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var part = doc.MainDocumentPart.DocumentSettingsPart.MailMergeRecipientDataPart;

                await Assert.That(part.MailMergeRecipients).IsNull();
                await Assert.That(part.Recipients).IsNotNull();
                await Assert.That(part.PartRootElement).IsNotNull();
                await Assert.That(part.PartRootElement).IsTypeOf<Recipients>();

                part.Recipients = new Recipients();

                Assert.ThrowsExactly<InvalidOperationException>(() => part.MailMergeRecipients = new DocumentFormat.OpenXml.Office.Word.MailMergeRecipients());
            }
        }

        [Test]
        public async Task Bug537858()
        {
            var s = new OpenSettings
            {
                MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007),
            };

            using (var stream = GetStream(TestFiles.Animation, true))
            using (var doc = PresentationDocument.Open(stream, true, s))
            {
                var sp = doc.PresentationPart.GetPartById("rId4") as SlidePart;
                var t = sp.Slide.ChildElements[2] as Transition;

                await Assert.That(t.ExtendedAttributes).IsEmpty();
                await Assert.That(t.NamespaceDeclarations).HasSingleItem();
            }
        }

        [Test]
        public async Task Bug544244()
        {
            var pageMargins = new DocumentFormat.OpenXml.Spreadsheet.PageMargins();
            pageMargins.Header = new DoubleValue();
            pageMargins.Header.InnerText = "0.51200000000000001";
            pageMargins.Top = 1;

            await Assert.That(pageMargins.Top.ToString()).IsEqualTo("1");
            await Assert.That(pageMargins.Header.InnerText).IsEqualTo("0.51200000000000001");
            await Assert.That(pageMargins.Header.Value).IsEqualTo(0.512);
            await Assert.That(pageMargins.Header.InnerText).IsEqualTo("0.51200000000000001");
        }

        [Test]
        public async Task Bug665268()
        {
            var comment = new DocumentFormat.OpenXml.Wordprocessing.Comment();
            comment.Date = new DateTimeValue();
            comment.Date.InnerText = "2007-04-24T15:42:11.037";
            await Assert.That(comment.Date.HasValue).IsTrue();
            await Assert.That(comment.Date.InnerText).IsEqualTo("2007-04-24T15:42:11.037");
        }
    }
}
