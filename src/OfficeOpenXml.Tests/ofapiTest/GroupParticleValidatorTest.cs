// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for GroupParticleValidatorTest and is intended
    /// to contain all GroupParticleValidatorTest Unit Tests
    /// </summary>
    public class GroupParticleValidatorTest
    {
        private const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleGroup()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var header = new Header();
            var expected = header;
            var particleConstraint = header.Metadata.Particle.Particle.Build(Version);

            // the complex type contains a <xsd:group .../> as child
            var target = particleConstraint.ParticleValidator as GroupParticleValidator;
            validationContext.Stack.Push(element: header);

            // <xsd:complexType name="CT_HdrFtr">
            //  <xsd:group ref="EG_BlockLevelElts" minOccurs="1" maxOccurs="unbounded" />
            // </xsd:complexType>

            // <xs:group name="EG_BlockLevelElts">
            //  <xs:choice>
            //    <xs:group ref="EG_BlockLevelEltsBase" minOccurs="0" maxOccurs="unbounded" />
            //    <xs:group ref="EG_BlockLevelChunkElts" minOccurs="0" maxOccurs="unbounded" />
            //  </xs:choice>
            // </xs:group>

            // <xs:group name="EG_BlockLevelEltsBase">
            //  <xs:choice>
            //    <xs:element name="altChunk" type="CT_AltChunk" minOccurs="0" maxOccurs="unbounded"></xs:element>
            //  </xs:choice>
            // </xs:group>

            // <xsd:group name="EG_BlockLevelChunkElts">
            //  <xsd:choice>
            //    <xsd:group ref="EG_ContentBlockContent" minOccurs="0" maxOccurs="unbounded" />
            //  </xsd:choice>
            // </xsd:group>

            // <xs:group name="EG_ContentBlockContent">
            //  <xs:choice>
            //    <xs:group ref="EG_ContentBlockContentBase" minOccurs="0" maxOccurs="unbounded" />
            //    <xs:group ref="EG_RunLevelElts" minOccurs="0" maxOccurs="unbounded" />
            //  </xs:choice>
            // </xs:group>

            // <xs:group name="EG_ContentBlockContentBase">
            //  <xs:choice>
            //    <xs:element name="customXml" type="CT_CustomXmlBlock"></xs:element>
            //    <xs:element name="sdt" type="CT_SdtBlock"></xs:element>
            //    <xs:element name="p" type="CT_P" minOccurs="0" maxOccurs="unbounded"></xs:element>
            //    <xs:element name="tbl" type="CT_Tbl" minOccurs="0" maxOccurs="unbounded"></xs:element>
            //  </xs:choice>
            // </xs:group>

            // ***** good case ******
            // empty is OK
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // Paragraph is ok
            header.Append(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // Table is ok
            header.Append(new Table());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more Paragraph is ok
            header.Append(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // Sdt is ok
            header.Append(new SdtBlock());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // altChunk is ok
            header.Append(new AltChunk());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // altChunk is ok
            header.Append(new AltChunk());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more Paragraph is ok
            header.Append(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******
            // first is invalid
            errorChild = header.PrependChild(new Run());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":altChunk");
            await Assert.That(validationContext.Errors[0].Description).Contains(":tbl");
            header.RemoveChild(errorChild);

            validationContext.Clear();

            // last is invalid
            errorChild = header.AppendChild(new Run());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":altChunk");
            await Assert.That(validationContext.Errors[0].Description).Contains(":tbl");
            header.RemoveChild(errorChild);
        }

        [Test]
        public async Task TestSimpleGroup2()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var sectPr = new SectionProperties();
            var expected = sectPr;
            var particleConstraint = sectPr.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: sectPr);

            // <xsd:complexType name="CT_SectPr">
            //  <xsd:sequence>
            //    <xsd:group ref="EG_HdrFtrReferences" minOccurs="0" maxOccurs="6"></xsd:group>
            //    <xsd:group ref="EG_SectPrContents" minOccurs="0"></xsd:group>
            //    <xsd:element name="sectPrChange" type="CT_SectPrChange" minOccurs="0">
            //  </xsd:sequence>
            //  <xsd:attributeGroup ref="AG_SectPrAttributes"></xsd:attributeGroup>
            // </xsd:complexType>

            // <xsd:group name="EG_HdrFtrReferences">
            //  <xsd:choice>
            //    <xsd:element name="headerReference" type="CT_HdrFtrRef" minOccurs="0">
            //    <xsd:element name="footerReference" type="CT_HdrFtrRef" minOccurs="0">
            //  </xsd:choice>
            // </xsd:group>

            // <xsd:group name="EG_SectPrContents">
            //  <xsd:sequence>
            //    <xsd:element name="footnotePr" type="CT_FtnProps" minOccurs="0">
            //    <xsd:element name="endnotePr" type="CT_EdnProps" minOccurs="0">
            //    <xsd:element name="type" type="CT_SectType" minOccurs="0">
            //    <xsd:element name="pgSz" type="CT_PageSz" minOccurs="0">
            //    <xsd:element name="pgMar" type="CT_PageMar" minOccurs="0">
            //    <xsd:element name="paperSrc" type="CT_PaperSource" minOccurs="0">
            //    <xsd:element name="pgBorders" type="CT_PageBorders" minOccurs="0">
            //    <xsd:element name="lnNumType" type="CT_LineNumber" minOccurs="0">
            //    <xsd:element name="pgNumType" type="CT_PageNumber" minOccurs="0">
            //    <xsd:element name="cols" type="CT_Columns" minOccurs="0">
            //    <xsd:element name="formProt" type="CT_OnOff" minOccurs="0">
            //    <xsd:element name="vAlign" type="CT_VerticalJc" minOccurs="0">
            //    <xsd:element name="noEndnote" type="CT_OnOff" minOccurs="0">
            //    <xsd:element name="titlePg" type="CT_OnOff" minOccurs="0">
            //    <xsd:element name="textDirection" type="CT_TextDirection" minOccurs="0">
            //    <xsd:element name="bidi" type="CT_OnOff" minOccurs="0">
            //    <xsd:element name="rtlGutter" type="CT_OnOff" minOccurs="0">
            //    <xsd:element name="docGrid" type="CT_DocGrid" minOccurs="0">
            //    <xsd:element name="printerSettings" type="CT_Rel" minOccurs="0">
            //  </xsd:sequence>
            // </xsd:group>

            // ***** good case ******
            // empty is ok
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // headerReference is ok
            sectPr.Append(new HeaderReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // headerReference and footerReference
            sectPr.Append(new FooterReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // footerReference
            sectPr.RemoveChild(sectPr.FirstChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // 3 group <= 6, ok
            sectPr.Append(new HeaderReference(), new HeaderReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // 5 group <= 6, ok
            sectPr.Append(new HeaderReference(), new HeaderReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // 6 group <= 6, ok
            sectPr.Append(new HeaderReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // no EG_SectPrContents is ok
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new FooterReference(), new SectionPropertiesChange());
            await Assert.That(validationContext.Valid).IsTrue();

            // test EG_SectPrContents
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new FooterReference(), new SectionType());
            await Assert.That(validationContext.Valid).IsTrue();

            sectPr.AppendChild(new PaperSource());
            await Assert.That(validationContext.Valid).IsTrue();

            sectPr.AppendChild(new TitlePage());
            await Assert.That(validationContext.Valid).IsTrue();

            sectPr.AppendChild(new PrinterSettingsReference());
            await Assert.That(validationContext.Valid).IsTrue();

            sectPr.AppendChild(new SectionPropertiesChange());
            await Assert.That(validationContext.Valid).IsTrue();

            sectPr.RemoveAllChildren();
            sectPr.Append(new SectionPropertiesChange());
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // 7 group > 6, error
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new HeaderReference(), new FooterReference(), new FooterReference(), new HeaderReference(), new HeaderReference());
            errorChild = sectPr.AppendChild(new HeaderReference());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // first is invalid
            errorChild = sectPr.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":headerReference");
            await Assert.That(validationContext.Errors[0].Description).Contains(":footerReference");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(":footnotePr");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(":sectPrChange");
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // invalid child in middle
            errorChild = sectPr.InsertBefore(new Paragraph(), sectPr.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // order wrong
            errorChild = sectPr.FirstChild;
            sectPr.PrependChild(new SectionType());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // dup error
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new PaperSource());
            errorChild = sectPr.AppendChild(new PaperSource());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // out of order error
            errorChild = sectPr.AppendChild(new SectionType());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // out of order error
            sectPr.AppendChild(new SectionPropertiesChange());
            errorChild = sectPr.AppendChild(new SectionType());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
        }
    }
}
