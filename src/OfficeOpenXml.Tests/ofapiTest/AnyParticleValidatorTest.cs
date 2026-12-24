// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;
using OfficeOpenXml.Vml;

namespace OfficeOpenXml.Tests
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
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var textBox = new TextBox();
            var particleConstraint = textBox.Metadata.Particle.Particle.Build(FileFormatVersions.Office2007);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: textBox);

            // <xsd:complexType name="CT_Textbox">
            //  <xsd:choice>
            //    <xsd:element ref="w:txbxContent" minOccurs="0" />
            //    <xsd:any namespace="##local" processContents="skip" />
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            log.Validate(target, validationContext);

            // any element without namespace is ok
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("test"));
            await Assert.That(string.IsNullOrEmpty(errorChild.NamespaceUri)).IsTrue();
            log.Validate(target, validationContext);
            textBox.RemoveChild(errorChild);

            // ***** error case ******

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new TextBox());
            log.Validate(target, validationContext);
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement(string.Empty, "test", "http://test"));
            log.Validate(target, validationContext);
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // any element with namespace is invalid
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("t", "test", "http://test"));
            log.Validate(target, validationContext);
            textBox.RemoveChild(errorChild);

            validationContext.Clear();

            // only one element without namespace is allowed
            textBox.AppendChild(new OpenXmlUnknownElement("test"));
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("errorElement"));
            log.Validate(target, validationContext);
            textBox.RemoveAllChildren();

            validationContext.Clear();

            // only one element without namespace is allowed
            textBox.AppendChild(new OpenXmlUnknownElement("test"));
            errorChild = textBox.AppendChild(new OpenXmlUnknownElement("test"));
            log.Validate(target, validationContext);
            textBox.RemoveAllChildren();

            await Verify(log.ToString());
        }
    }
}
