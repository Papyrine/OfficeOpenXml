// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Vml;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for AnyParticleValidatorTest and is intended
    /// to contain all AnyParticleValidatorTest Unit Tests
    /// </summary>
    public class AnyParticleValidatorTest
    {
        [Test]
        public async Task AnyParticleValidateTest()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var textBox = new TextBox();
            var particleConstraint = textBox.Metadata.Particle.Particle.Build(FileFormatVersions.Office2007);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: textBox);
            var expected = textBox;

            // <xsd:complexType name="CT_Textbox">
            //  <xsd:choice>
            //    <xsd:element ref="w:txbxContent" minOccurs="0" />
            //    <xsd:any namespace="##local" processContents="skip" />
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // any element without namespace is ok
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("test"));
            await Assert.That(string.IsNullOrEmpty(errorChild.NamespaceUri)).IsTrue();
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();
            textBox.RemoveChild(errorChild);

            // ***** error case ******

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new TextBox());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":txbxContent");
            await Assert.That(validationContext.Errors[0].Description).Contains("##local");
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement(string.Empty, "test", "http://test"));
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":txbxContent");
            await Assert.That(validationContext.Errors[0].Description).Contains("##local");
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("t", "test", "http://test"));
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":txbxContent");
            await Assert.That(validationContext.Errors[0].Description).Contains("##local");
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // only one element without namespace is allowed
            textBox.AppendChild(new OpenXmlUnknownElement("test"));
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("errorElement"));
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            textBox.RemoveAllChildren();

            validationContext.Clear();

            // only one element without namespace is allowed
            textBox.AppendChild(new OpenXmlUnknownElement("test"));
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("test"));
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
            textBox.RemoveAllChildren();
        }
    }
}
