// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Vml.Office;

namespace DocumentFormat.OpenXml.Tests
{
    public class AllParticleValidatorTest
    {
        private const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleAll()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var properties = new Properties();
            var particleConstraint = properties.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as AllParticleValidator;
            validationContext.Stack.Push(element: properties);
            var expected = properties;

            // <xsd:complexType name="CT_Properties">
            //  <xsd:all>
            //    <xsd:element name="Template" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="Manager" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="Company" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="Pages" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="Words" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="Characters" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="PresentationFormat" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="Lines" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="Paragraphs" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="Slides" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="Notes" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="TotalTime" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="HiddenSlides" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="MMClips" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="ScaleCrop" minOccurs="0" maxOccurs="1" type="xsd:boolean">
            //    <xsd:element name="HeadingPairs" minOccurs="0" maxOccurs="1" type="CT_VectorVariant">
            //    <xsd:element name="TitlesOfParts" minOccurs="0" maxOccurs="1" type="CT_VectorLpstr">
            //    <xsd:element name="LinksUpToDate" minOccurs="0" maxOccurs="1" type="xsd:boolean">
            //    <xsd:element name="CharactersWithSpaces" minOccurs="0" maxOccurs="1" type="xsd:int">
            //    <xsd:element name="SharedDoc" minOccurs="0" maxOccurs="1" type="xsd:boolean">
            //    <xsd:element name="HyperlinkBase" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="HLinks" minOccurs="0" maxOccurs="1" type="CT_VectorVariant">
            //    <xsd:element name="HyperlinksChanged" minOccurs="0" maxOccurs="1" type="xsd:boolean">
            //    <xsd:element name="DigSig" minOccurs="0" maxOccurs="1" type="CT_DigSigBlob">
            //    <xsd:element name="Application" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="AppVersion" minOccurs="0" maxOccurs="1" type="xsd:string">
            //    <xsd:element name="DocSecurity" minOccurs="0" maxOccurs="1" type="xsd:int">
            //  </xsd:all>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any one is ok
            properties.AppendChild(new Company());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any order is ok
            properties.AppendChild(new Template());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any order is ok
            properties.AppendChild(new DocumentSecurity());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any order is ok
            properties.AppendChild(new HyperlinkBase());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // first is invalid
            errorChild = properties.PrependChild(new Properties());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":Template");
            await Assert.That(validationContext.Errors[0].Description).Contains(":DocSecurity");
            properties.RemoveChild(errorChild);

            validationContext.Clear();

            // invalid child in middle
            errorChild = properties.InsertBefore(new Properties(), properties.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(":Template");
            await Assert.That(validationContext.Errors[0].Description).Contains(":AppVersion");
            properties.RemoveChild(errorChild);

            validationContext.Clear();

            // dup
            errorChild = properties.FirstChild;
            properties.PrependChild(new Company());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_AllElement");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            properties.RemoveChild(errorChild);
        }

        [Test]
        public async Task TestSimpleAll2()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var shapeLayout = new ShapeLayout();
            var particleConstraint = shapeLayout.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as AllParticleValidator;
            validationContext.Stack.Push(element: shapeLayout);
            var expected = shapeLayout;

            // <xsd:complexType name="CT_ShapeLayout">
            //  <xsd:all>
            //    <xsd:element name="idmap" type="CT_IdMap" minOccurs="0">
            //    <xsd:element name="regrouptable" type="CT_RegroupTable" minOccurs="0">
            //    <xsd:element name="rules" type="CT_Rules" minOccurs="0">
            //  </xsd:all>
            //  <xsd:attributeGroup ref="v:AG_Ext" />
            // </xsd:complexType>

            // ***** good case ******

            // empty is ok
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any one is ok
            shapeLayout.AppendChild(new RegroupTable());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any order is ok
            shapeLayout.AppendChild(new ShapeIdMap());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any order is ok
            shapeLayout.AppendChild(new Rules());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // first is invalid
            errorChild = shapeLayout.PrependChild(new Paragraphs());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":idmap");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rules");
            shapeLayout.RemoveChild(errorChild);

            validationContext.Clear();

            // invalid child in middle
            errorChild = shapeLayout.InsertBefore(new Paragraphs(), shapeLayout.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rules");
            shapeLayout.RemoveChild(errorChild);

            validationContext.Clear();

            // dup
            errorChild = shapeLayout.FirstChild;
            shapeLayout.PrependChild(new RegroupTable());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_AllElement");
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            shapeLayout.RemoveChild(errorChild);
        }
    }
}
