// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Drawing.Diagrams;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    /// <summary>
    /// This is a test class for SequenceParticleValidatorTest and is intended
    /// to contain all SequenceParticleValidatorTest Unit Tests
    /// </summary>
    public class SequenceParticleValidatorTest
    {
        const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleSequence4()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;
            var categories = new ColorTransformCategories();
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
            log.Validate(target, validationContext);

            categories.AppendChild(new ColorTransformCategory());
            log.Validate(target, validationContext);

            categories.AppendChild(new ColorTransformCategory());
            log.Validate(target, validationContext);

            categories.AppendChild(new ColorTransformCategory());
            log.Validate(target, validationContext);

            // ***** error case ******

            // 1st child is invalid
            errorChild = categories.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // last child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 2nd child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.InsertAfter(new Paragraph(), categories.FirstChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 3rd child is invalid
            categories.RemoveChild(errorChild);
            errorChild = categories.InsertBefore(new Paragraph(), categories.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // only one invalid child
            categories.RemoveAllChildren();
            errorChild = categories.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleSequence3()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            var divs = new Divs();
            OpenXmlElement errorChild;

            var particleConstraint = divs.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: divs);

            // <xsd:complexType name="CT_Divs">
            //  <xsd:sequence minOccurs="1" maxOccurs="unbounded">
            //    <xsd:element name="div" type="CT_Div">
            //  </xsd:sequence>
            // </xsd:complexType

            // ***** good case ******
            divs.AppendChild(new Div());
            log.Validate(target, validationContext);

            divs.AppendChild(new Div());
            log.Validate(target, validationContext);

            divs.AppendChild(new Div());
            log.Validate(target, validationContext);

            // ***** error case ******

            // 1st child is invalid
            errorChild = divs.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // last child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 2nd child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.InsertAfter(new Paragraph(), divs.FirstChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 3rd child is invalid
            divs.RemoveChild(errorChild);
            errorChild = divs.InsertBefore(new Paragraph(), divs.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // empty,
            divs.RemoveAllChildren();
            log.Validate(target, validationContext);

            validationContext.Clear();

            // only one invalid child
            errorChild = divs.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleSequence2()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            var ruby = new Ruby();
            OpenXmlElement errorChild;

            var particleConstraint = ruby.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as SequenceParticleValidator;
            validationContext.Stack.Push(element: ruby);

            // <xsd:complexType name="CT_Ruby">
            //  <xsd:sequence>
            //    <xsd:element name="rubyPr" type="CT_RubyPr">
            //    <xsd:element name="rt" type="CT_RubyContent">
            //    <xsd:element name="rubyBase" type="CT_RubyContent">
            //  </xsd:sequence>
            // </xsd:complexType>}

            // ***** good case ******
            ruby.Append(new RubyProperties(), new RubyContent(), new RubyBase());
            log.Validate(target, validationContext);

            // ***** error case ******

            // No RubyBase child, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // No RubyContent child, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // Empty, incomplete error
            ruby.RemoveChild(ruby.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // No RubyContent child, incomplete error
            ruby.Append(new RubyProperties(), new RubyBase());
            errorChild = ruby.LastChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // No RubyProperties child, incomplete error
            ruby.RemoveAllChildren();
            ruby.Append(new RubyContent(), new RubyBase());
            errorChild = ruby.FirstChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // first should be RubyProperties()
            ruby.PrependChild(new RubyContent());
            errorChild = ruby.FirstChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 2nd and 3rd are same element, error
            errorChild = ruby.FirstChild.NextSibling();
            ruby.PrependChild(new RubyProperties());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleSequence()
        {
            var log = new ValidationLog();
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
            log.Validate(target, validationContext);

            ddList.AppendChild(new DropDownListSelection());
            log.Validate(target, validationContext);

            ddList.AppendChild(new DefaultDropDownListItemIndex());
            log.Validate(target, validationContext);

            ddList.AppendChild(new ListEntryFormField());
            log.Validate(target, validationContext);

            ddList.AppendChild(new ListEntryFormField());
            log.Validate(target, validationContext);

            // ***** error case ******
            ddList = new DropDownListFormField();
            validationContext.Stack.Push(element: ddList);

            // invalid child
            OpenXmlElement errorChild = ddList.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 2nd child is invalid
            ddList.PrependChild(new DropDownListSelection());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // the sequence of the first 2 children are wrong
            errorChild = ddList.FirstChild;
            ddList.PrependChild(new DefaultDropDownListItemIndex());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // 1st and 2nd are same type, maxOccurs error
            errorChild = ddList.FirstChild;
            ddList.PrependChild(new DefaultDropDownListItemIndex());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // the 2nd and 3rd are same type, maxOccurs error
            ddList.PrependChild(new DropDownListSelection());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // expectedNode are now the 4th, the first 3 are OK.
            ddList.InsertAfter(new ListEntryFormField(), errorChild);
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }
    }
}
