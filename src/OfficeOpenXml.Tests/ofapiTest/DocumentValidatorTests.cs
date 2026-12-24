// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for SchemaValidatorTest and is intended
    /// to contain all SchemaValidatorTest Unit Tests
    /// </summary>
    public class DocumentValidatorTests
    {
        /// <summary>
        /// A test for Validating LeafElement.
        /// </summary>
        [Test]
        public async Task LeafElementValidateTest()
        {
            var runOuterXml = "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:rPr><w:strike /><w:vanish><!-- comments is OK --></w:vanish><w:webHidden><w:invalidChild /></w:webHidden></w:rPr>" +
            "<w:t>Run Text.</w:t><w:t><!-- comments is ok -->Text 2</w:t><w:t>Text 3.<invalidElement /></w:t></w:r>";

            var target = new DocumentValidator(new ValidationCache(FileFormatVersions.Office2007));
            var openxmlElement = new Run(runOuterXml);
            var result = target.Validate(openxmlElement);

            await Assert.That(result).Count().IsEqualTo(2);
            await Assert.That(result[0].Node).IsSameReferenceAs(openxmlElement.LastChild);
            await Assert.That(result[0].Id).IsEqualTo("Sch_InvalidChildinLeafElement");
            await Assert.That(result[0].Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:t' is a leaf element and cannot contain children.");
            await Assert.That(result[1].Node).IsSameReferenceAs(openxmlElement.GetFirstChild<RunProperties>().WebHidden);
            await Assert.That(result[1].Id).IsEqualTo("Sch_InvalidChildinLeafElement");
            await Assert.That(result[1].Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:webHidden' is a leaf element and cannot contain children.");
        }
    }
}
