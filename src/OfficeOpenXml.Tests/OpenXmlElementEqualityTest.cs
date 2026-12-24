// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    public class OpenXmlElementEqualityTest
    {
        [Test]
        public async Task NullTest()
        {
            var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var para = new Paragraph(paragraphOuterXmlrsidP001);

#pragma warning disable xUnit2003 // Do not use equality check to test for null value
            await Assert.That(OpenXmlElementComparers.Default.Equals(null, para)).IsFalse();
#pragma warning restore xUnit2003 // Do not use equality check to test for null value
        }

        [Test]
        public async Task ReferenceEqualsTest()
        {
            // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
            var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var para = new Paragraph(paragraphOuterXmlrsidP001);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue();
        }

        [Test]
        public async Task AttributeTest()
        {
            // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
            var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphOuterXmlrsidP002 = "<w:p w:rsidP=\"002\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var para = new Paragraph(paragraphOuterXmlrsidP001);
            var paraDifferentAttributeValue = new Paragraph(paragraphOuterXmlrsidP002);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue();

            // Different attribute values should not be the same.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraDifferentAttributeValue)).IsFalse();

            para.MakeSureParsed();
            paraDifferentAttributeValue.MakeSureParsed();

            // Different attribute values should not be the same.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraDifferentAttributeValue)).IsFalse();
        }

        /// <summary>
        /// Test that shows extended attributes are considered in equality.
        /// </summary>
        [Test]
        public async Task ExtendedAttributeTest()
        {
            // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
            var paragraphWithFooExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo=\"bar\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphWithFooExtendedAttributeDifferent = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo=\"different\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphWithBarExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" bar=\"different\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphWithBarNoExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var para = new Paragraph(paragraphWithFooExtendedAttribute);
            var para2 = new Paragraph(paragraphWithFooExtendedAttribute);
            var paraFooExtendedAttribute = new Paragraph(paragraphWithFooExtendedAttributeDifferent);
            var paraBarExtendedAttribute = new Paragraph(paragraphWithBarExtendedAttribute);
            var paraNoExtendedAttribute = new Paragraph(paragraphWithBarNoExtendedAttribute);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue(); // Ref equality should always be equal.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, para2)).IsTrue(); // Identity equality.

            para.MakeSureParsed();
            para2.MakeSureParsed();
            paraFooExtendedAttribute.MakeSureParsed();
            paraBarExtendedAttribute.MakeSureParsed();
            paraNoExtendedAttribute.MakeSureParsed();

            // Extended attributes with same attribute name but different value.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraFooExtendedAttribute)).IsFalse();

            var comparerWithoutExtendedAttributes = OpenXmlElementComparers.Create(new OpenXmlElementEqualityOptions
            {
                IncludeExtendedAttributes = false
            });

            // Unless extended attributes are not considered.
            await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraFooExtendedAttribute)).IsTrue();

            // Extended attribute with different attribute name.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraBarExtendedAttribute)).IsFalse();

            // Unless extended attributes are not considered.
            await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraBarExtendedAttribute)).IsTrue();

            // With different amount of extended attributes.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraNoExtendedAttribute)).IsFalse();

            // Unless extended attributes are not considered.
            await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraNoExtendedAttribute)).IsTrue();
        }

        [Test]
        public async Task DifferentChildValueTest()
        {
            // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
            var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
            var paraChildRun2Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paraChildRun1 = new Paragraph(paraChildRun1Xml);
            var paraChildRun2 = new Paragraph(paraChildRun2Xml);

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

            paraChildRun1.MakeSureParsed();
            paraChildRun2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
        }

        /// <summary>
        /// Test that documents the specified order of children matters for unparsed equality checks, but not parse equality checks.
        /// </summary>
        [Test]
        public async Task ChildrenOrderingSameButDifferentNamespace()
        {
            var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><m:r xmlns:m=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/><w:r/></w:p>";
            var paraXml2 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><m:r xmlns:m=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/></w:p>";
            var para1 = new Paragraph(paraXml1);
            var para2 = new Paragraph(paraXml2);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            para1.MakeSureParsed();
            para2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
        }

        /// <summary>
        /// Test that documents the specified order of children isn't guaranteed for equality.
        /// </summary>
        [Test]
        public async Task ChildrenOrderingDifferentChildren()
        {
            var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:sdt/><w:r/></w:p>";
            var paraXml2 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><w:sdt/></w:p>";
            var para1 = new Paragraph(paraXml1);
            var para2 = new Paragraph(paraXml2);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            para1.MakeSureParsed();
            para2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
        }

        [Test]
        public async Task DifferentAmountOfChildrenTest()
        {
            var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/></w:p>";
            var paraChildRun2Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><w:t/></w:p>";
            var paraChildRun1 = new Paragraph(paraChildRun1Xml);
            var paraChildRun2 = new Paragraph(paraChildRun2Xml);

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

            paraChildRun1.MakeSureParsed();
            paraChildRun2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
        }

        /// <summary>
        /// Test that shows namespaces is considered for equality.
        /// </summary>
        [Test]
        public async Task NamespaceDifferenceTest()
        {
            // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
            var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
            var paraChildRun2Xml = "<q:p q:rsidP=\"001\" xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:r><q:t>Run Text.</q:t><q:t>Run 1.</q:t></q:r></q:p>";
            var paraChildRun1 = new Paragraph(paraChildRun1Xml);
            var paraChildRun2 = new Paragraph(paraChildRun2Xml);

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

            paraChildRun1.MakeSureParsed();
            paraChildRun2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
        }

        /// <summary>
        /// Test that documents the specified order of attributes matters for unparsed equality checks, but not parse equality checks.
        /// </summary>
        [Test]
        public async Task AttributeOrderingTest()
        {
            var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"123\"/>";
            var paraXml2 = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"/>";
            var para1 = new Paragraph(paraXml1);
            var para2 = new Paragraph(paraXml2);

            // While unparsed, there is no guarantees for ordering on attributes fpr equality.
            // The order in the input XML doc is used.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            para1.MakeSureParsed();
            para2.MakeSureParsed();

            // After parsing the order from schema is used.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsTrue();
        }

        /// <summary>
        /// Test that documents the specified order of extended attributes matters for equality.
        /// </summary>
        [Test]
        public async Task ExtendedAttributeOrderingTest()
        {
            var paraChildRun1Xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo1=\"bar1\" foo2=\"bar2\"/>";
            var paraChildRun2Xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo2=\"bar2\" foo1=\"bar1\" />";
            var para1 = new Paragraph(paraChildRun1Xml);
            var para2 = new Paragraph(paraChildRun2Xml);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            // Order is still important after parsing, since schema doesn't define order for extended attributes.
            para1.MakeSureParsed();
            para2.MakeSureParsed();

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
        }

        /// <summary>
        /// Test that shows Markup Compatibility Attributes are accounted for for equality.
        /// </summary>
        [Test]
        public async Task MarkupAttributeTest()
        {
            var xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>";
            var para1 = new Paragraph(xml);
            var para2 = new Paragraph(xml);

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsTrue();

            para2.SetPreserveElements("*");

            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            para1.SetPreserveAttributes("*");

            // Test that different MC attributes are not equal.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

            // Unless it is selected that it shouldn't be considered in equality tests.
            await Assert.That(OpenXmlElementComparers.Create(new OpenXmlElementEqualityOptions
            {
                IncludeMCAttributes = false
            }).Equals(para1, para1)).IsTrue();
        }

        /// <summary>
        /// Test that shows <see cref="OpenXmlElementEqualityOptions.RequireParsed"/> will triggering parsing.
        /// </summary>
        [Test]
        public async Task IgnoreParseTest()
        {
            var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"123\"/>";
            var paraXml2 = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"/>";
            var para1 = new Paragraph(paraXml1);
            var para2 = new Paragraph(paraXml2);

            // While unparsed, there is no guarantees for ordering on attributes fpr equality.
            // The order in the input XML doc is used. Use Comparer to ensure parsed.
            await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
            await Assert.That(OpenXmlElementComparers.Create(new OpenXmlElementEqualityOptions
            {
                RequireParsed = true
            }).Equals(para1, para2)).IsTrue();
        }

        /// <summary>
        /// Test that documents that GetHashCode is stable, allowing for GetHashCode/Equals to be used in dictionary/hashset.
        /// </summary>
        [Test]
        public async Task GetHashCodeEqualityTest()
        {
            var hs = new HashSet<OpenXmlElement>(OpenXmlElementComparers.Default);

            var paraXml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
            var para1 = new Paragraph(paraXml);
            var para2 = new Paragraph(paraXml);

            para1.MakeSureParsed();
            para2.MakeSureParsed();

            hs.Add(para1);

            await Assert.That(hs).Contains(para2);
        }
    }
}
