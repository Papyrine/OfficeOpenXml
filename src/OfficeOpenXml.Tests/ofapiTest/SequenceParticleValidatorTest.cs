// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Drawing.Diagrams;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for SequenceParticleValidatorTest and is intended
    /// to contain all SequenceParticleValidatorTest Unit Tests
    /// </summary>
    public class SequenceParticleValidatorTest
    {
        private const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleSequence4()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;
            var categories = new ColorTransformCategories();
            var expected = categories;
            var particleConstraint = categories.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: categories);

            // <xsd:complexType name="CT_CTCategories">
            //  <xsd:sequence minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="cat" type="CT_CTCategory" minOccurs="0" maxOccurs="unbounded">
            //  </xsd:sequence>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            categories.AppendChild(new ColorTransformCategory());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            categories.AppendChild(new ColorTransformCategory());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            categories.AppendChild(new ColorTransformCategory());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // 1st child is invalid
            errorChild = categories.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":cat");

            validationContext.Clear();

            // last child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":cat");

            validationContext.Clear();

            // 2nd child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.InsertAfter(new Paragraph(), categories.FirstChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":cat");

            validationContext.Clear();

            // 3rd child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.InsertBefore(new Paragraph(), categories.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":cat");

            validationContext.Clear();

            // only one invalid child
            categories.RemoveAllChildren();
            errorChild = categories.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":cat");
        }

        [Test]
        public async Task TestSimpleSequence3()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            var divs = new Divs();
            OpenXmlElement errorChild;

            var particleConstraint = divs.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: divs);
            var expected = divs;

            // <xsd:complexType name="CT_Divs">
            //  <xsd:sequence minOccurs="1" maxOccurs="unbounded">
            //    <xsd:element name="div" type="CT_Div">
            //  </xsd:sequence>
            // </xsd:complexType

            // ***** good case ******
            divs.AppendChild(new Div());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            divs.AppendChild(new Div());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            divs.AppendChild(new Div());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // 1st child is invalid
            errorChild = divs.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");

            validationContext.Clear();

            // last child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");

            validationContext.Clear();

            // 2nd child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.InsertAfter(new Paragraph(), divs.FirstChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");

            validationContext.Clear();

            // 3rd child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.InsertBefore(new Paragraph(), divs.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");

            validationContext.Clear();

            // empty,
            divs.RemoveAllChildren();
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");

            validationContext.Clear();

            // only one invalid child
            errorChild = divs.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":div");
        }

        [Test]
        public async Task TestSimpleSequence2()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            var ruby = new Ruby();
            OpenXmlElement errorChild;

            var particleConstraint = ruby.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: ruby);
            var expected = ruby;

            // <xsd:complexType name="CT_Ruby">
            //  <xsd:sequence>
            //    <xsd:element name="rubyPr" type="CT_RubyPr">
            //    <xsd:element name="rt" type="CT_RubyContent">
            //    <xsd:element name="rubyBase" type="CT_RubyContent">
            //  </xsd:sequence>
            // </xsd:complexType>}

            // ***** good case ******
            ruby.Append(new RubyProperties(), new RubyContent(), new RubyBase());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // No RubyBase child, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rubyBase");

            validationContext.Clear();

            // No RubyContent child, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rt");

            validationContext.Clear();

            // Empty, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rubyPr");

            validationContext.Clear();

            // No RubyContent child, incomplete error
            ruby.Append(new RubyProperties(), new RubyBase());
            errorChild = ruby.LastChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rt");

            validationContext.Clear();

            // No RubyProperties child, incomplete error
            ruby.RemoveAllChildren();
            ruby.Append(new RubyContent(), new RubyBase());
            errorChild = ruby.FirstChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rubyPr");

            validationContext.Clear();

            // first should be RubyProperties()
            ruby.PrependChild(new RubyContent());
            errorChild = ruby.FirstChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rubyPr");

            validationContext.Clear();

            // 2nd and 3rd are same element, error
            errorChild = ruby.FirstChild.NextSibling();
            ruby.PrependChild(new RubyProperties());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rt");
        }

        [Test]
        public async Task TestSimpleSequence()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());

            // <xsd:complexType name="CT_FFDDList">
            //  <xsd:sequence>
            //    <xsd:element name="result" type="CT_DecimalNumber" minOccurs="0">
            //    <xsd:element name="default" type="CT_DecimalNumber" minOccurs="0">
            //    <xsd:element name="listEntry" type="CT_String" minOccurs="0" maxOccurs="unbounded">
            //  </xsd:sequence>
            // </xsd:complexType>
            var ddList = new DropDownListFormField();
            var particleConstraint = ddList.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;

            validationContext.Stack.Push(element: ddList);

            // ***** good case ******
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ddList.AppendChild(new DropDownListSelection());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ddList.AppendChild(new DefaultDropDownListItemIndex());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ddList.AppendChild(new ListEntryFormField());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ddList.AppendChild(new ListEntryFormField());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******
            ddList = new DropDownListFormField();
            validationContext.Stack.Push(element: ddList);
            var expected = ddList;

            // invalid child
            OpenXmlElement errorChild = ddList.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":result");

            validationContext.Clear();

            // 2nd child is invalid
            ddList.PrependChild(new DropDownListSelection());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // the sequence of the first 2 children are wrong
            errorChild = ddList.FirstChild;
            ddList.PrependChild(new DefaultDropDownListItemIndex());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // 1st and 2nd are same type, maxOccurs error
            errorChild = ddList.FirstChild;
            ddList.PrependChild(new DefaultDropDownListItemIndex());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // the 2nd and 3rd are same type, maxOccurs error
            ddList.PrependChild(new DropDownListSelection());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // expectedNode are now the 4th, the first 3 are OK.
            ddList.InsertAfter(new ListEntryFormField(), errorChild);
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
