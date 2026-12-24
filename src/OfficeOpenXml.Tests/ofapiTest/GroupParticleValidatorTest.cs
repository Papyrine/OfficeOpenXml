// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    /// <summary>
    /// This is a test class for GroupParticleValidatorTest and is intended
    /// to contain all GroupParticleValidatorTest Unit Tests
    /// </summary>
    public class GroupParticleValidatorTest
    {
        const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleGroup()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var header = new Header();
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
            log.Validate(target, validationContext);

            // Paragraph is ok
            header.Append(new Paragraph());
            log.Validate(target, validationContext);

            // Table is ok
            header.Append(new Table());
            log.Validate(target, validationContext);

            // more Paragraph is ok
            header.Append(new Paragraph());
            log.Validate(target, validationContext);

            // Sdt is ok
            header.Append(new SdtBlock());
            log.Validate(target, validationContext);

            // altChunk is ok
            header.Append(new AltChunk());
            log.Validate(target, validationContext);

            // altChunk is ok
            header.Append(new AltChunk());
            log.Validate(target, validationContext);

            // more Paragraph is ok
            header.Append(new Paragraph());
            log.Validate(target, validationContext);

            // ***** error case ******
            // first is invalid
            errorChild = header.PrependChild(new Run());
            log.Validate(target, validationContext);
            header.RemoveChild(errorChild);

            validationContext.Clear();

            // last is invalid
            errorChild = header.AppendChild(new Run());
            log.Validate(target, validationContext);
            header.RemoveChild(errorChild);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleGroup2()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var sectPr = new SectionProperties();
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
            log.Validate(target, validationContext);

            // headerReference is ok
            sectPr.Append(new HeaderReference());
            log.Validate(target, validationContext);

            // headerReference and footerReference
            sectPr.Append(new FooterReference());
            log.Validate(target, validationContext);

            // footerReference
            sectPr.RemoveChild(sectPr.FirstChild);
            log.Validate(target, validationContext);

            // 3 group <= 6, ok
            sectPr.Append(new HeaderReference(), new HeaderReference());
            log.Validate(target, validationContext);

            // 5 group <= 6, ok
            sectPr.Append(new HeaderReference(), new HeaderReference());
            log.Validate(target, validationContext);

            // 6 group <= 6, ok
            sectPr.Append(new HeaderReference());
            log.Validate(target, validationContext);

            // no EG_SectPrContents is ok
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new FooterReference(), new SectionPropertiesChange());

            // test EG_SectPrContents
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new FooterReference(), new SectionType());

            sectPr.AppendChild(new PaperSource());

            sectPr.AppendChild(new TitlePage());

            sectPr.AppendChild(new PrinterSettingsReference());

            sectPr.AppendChild(new SectionPropertiesChange());

            sectPr.RemoveAllChildren();
            sectPr.Append(new SectionPropertiesChange());

            // ***** error case ******

            // 7 group > 6, error
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new HeaderReference(), new FooterReference(), new FooterReference(), new HeaderReference(), new HeaderReference());
            errorChild = sectPr.AppendChild(new HeaderReference());
            log.Validate(target, validationContext);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // first is invalid
            errorChild = sectPr.PrependChild(new Paragraph());
            log.Validate(target, validationContext);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // invalid child in middle
            errorChild = sectPr.InsertBefore(new Paragraph(), sectPr.LastChild);
            log.Validate(target, validationContext);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // order wrong
            errorChild = sectPr.FirstChild;
            sectPr.PrependChild(new SectionType());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // dup error
            sectPr.RemoveAllChildren();
            sectPr.Append(new HeaderReference(), new PaperSource());
            errorChild = sectPr.AppendChild(new PaperSource());
            log.Validate(target, validationContext);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // out of order error
            errorChild = sectPr.AppendChild(new SectionType());
            log.Validate(target, validationContext);
            sectPr.RemoveChild(errorChild);

            validationContext.Clear();

            // out of order error
            sectPr.AppendChild(new SectionPropertiesChange());
            errorChild = sectPr.AppendChild(new SectionType());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }
    }
}
