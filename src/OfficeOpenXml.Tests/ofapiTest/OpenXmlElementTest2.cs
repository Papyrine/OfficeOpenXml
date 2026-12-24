// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Framework.Metadata;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlElementTest2
    {
        /// <summary>
        /// TestGetPartRootElement.
        /// </summary>
        [Test]
        public async Task TestGetPartRootElement()
        {
            var p = new Paragraph(new Run());
            var body = new Body(p);

            var target = p.GetPartRootElement();
            await Assert.That(target).IsNull();

            var document = new Document(body);

            target = p.GetPartRootElement();
            await Assert.That(target).IsSameReferenceAs(document);
        }

        /// <summary>
        /// TestGetNextNonMiscElementSibling.
        /// </summary>
        [Test]
        public async Task TestGetNextNonMiscElementSibling()
        {
            var p = new Paragraph(new Run(), new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"), new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"), new Run(new Text()));
            OpenXmlElement target;

            target = p.GetNextNonMiscElementSibling();
            await Assert.That(target).IsNull();

            target = p.LastChild.GetNextNonMiscElementSibling();
            await Assert.That(target).IsNull();

            target = p.FirstChild.GetNextNonMiscElementSibling();
            await Assert.That(target).IsSameReferenceAs(p.LastChild);

            target = p.FirstChild.NextSibling().GetNextNonMiscElementSibling();
            await Assert.That(target).IsSameReferenceAs(p.LastChild);
        }

        /// <summary>
        /// TestGetFirstNonMiscElementChild.
        /// </summary>
        [Test]
        public async Task TestGetFirstNonMiscElementChild()
        {
            var p1 = new Paragraph(new Run(), new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"), new Run(new Text()));
            var p2 = new Paragraph(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"), new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"), new Run(new Text()));
            var p3 = new Paragraph();
            OpenXmlElement target;

            target = p1.GetFirstNonMiscElementChild();
            await Assert.That(target).IsSameReferenceAs(p1.FirstChild);

            target = p2.GetFirstNonMiscElementChild();
            await Assert.That(target).IsSameReferenceAs(p2.LastChild);

            target = p3.GetFirstNonMiscElementChild();
            await Assert.That(target).IsNull();
        }

        /// <summary>
        /// TestGetPartUri.
        /// </summary>
        [Test]
        public async Task TestGetPartUri()
        {
            var p = new Paragraph(new Run());
            var body = new Body(p);

            var target = p.GetPartUri();
            await Assert.That(target).IsNull();

            var document = new Document(body);

            target = p.GetPartUri();
            await Assert.That(target).IsNull();

            using (var stream = new MemoryStream())
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart();
                var run = new Run(new Text("Text"));
                doc.MainDocumentPart.Document = new Document(new Body(new Paragraph(new Run(), run)));

                target = run.GetPartUri();
                await Assert.That(target).IsSameReferenceAs(doc.MainDocumentPart.Uri);
                await Assert.That(target).IsEqualTo(new Uri("/word/document.xml", UriKind.Relative));
            }
        }

        /// <summary>
        /// TestGetXPathIndex.
        /// </summary>
        [Test]
        public async Task TestGetXPathIndex()
        {
            var p = new Paragraph(new ParagraphProperties());
            var target = -1;

            target = p.GetXPathIndex();
            await Assert.That(target).IsEqualTo(1);

            target = p.FirstChild.GetXPathIndex();
            await Assert.That(target).IsEqualTo(1);

            var run1 = p.AppendChild(new Run());
            var run2 = p.AppendChild(new Run());
            var bk1 = p.AppendChild(new BookmarkStart());
            var unknown1 = p.AppendChild(new OpenXmlUnknownElement("unknown"));
            var unknown2 = p.AppendChild(new OpenXmlUnknownElement("unknown"));
            var run3 = p.AppendChild(new Run());

            target = run1.GetXPathIndex();
            await Assert.That(target).IsEqualTo(1);

            target = run2.GetXPathIndex();
            await Assert.That(target).IsEqualTo(2);

            target = run3.GetXPathIndex();
            await Assert.That(target).IsEqualTo(3);

            target = bk1.GetXPathIndex();
            await Assert.That(target).IsEqualTo(1);

            target = unknown1.GetXPathIndex();
            await Assert.That(target).IsEqualTo(1);

            target = unknown2.GetXPathIndex();
            await Assert.That(target).IsEqualTo(2);
        }

        /// <summary>
        /// Tests if empty string is set when
        /// null value is given to setter
        /// </summary>
        [Test]
        public async Task TestSetRawOuterXmlField_NullValueIsSet_FieldShouldNotBeNull()
        {
            var openXmlElement = new Document();
            openXmlElement.RawOuterXml = null;
            await Assert.That(openXmlElement.RawOuterXml).IsNotNull();
        }

        /// <summary>
        /// Tests if proper string value is set when
        /// setter is invoked
        /// </summary>
        [Test]
        public async Task TestSetRawOuterXmlField_ValueIsSet_FieldShouldContainSetValue()
        {
            var openXmlElement = new Document();
            var testValue = "Some proper value";
            openXmlElement.RawOuterXml = testValue;
            await Assert.That(openXmlElement.RawOuterXml).IsEqualTo(testValue);
        }

        /// <summary>
        /// Tests if field is empty when empty string is set
        /// </summary>
        [Test]
        public async Task TestSetRawOuterXmlField_SetValueIsEmpty_FieldShouldBeEmpty()
        {
            var openXmlElement = new Document();
            openXmlElement.RawOuterXml = string.Empty;
            await Assert.That(openXmlElement.RawOuterXml).IsEqualTo(string.Empty);
        }

        [Test]
        public async Task CanSetNullValue()
        {
            var cell = new WithChildElement
            {
                Child = new ChildElement(),
            };

            await Assert.That(cell.Child).IsNotNull();

            cell.Child = null;

            await Assert.That(cell.Child).IsNull();
        }

        private class WithChildElement : OpenXmlCompositeElement
        {
            public ChildElement Child
            {
                get => GetElement(ChildElement.ElementType) as ChildElement;
                set => SetElement(value, ChildElement.ElementType);
            }

            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.Particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1)
                {
                    new ElementParticle(ChildElement.ElementType, 0, 1),
                };
        }

        private class ChildElement : OpenXmlLeafElement
        {
            public static OpenXmlSchemaType ElementType => new(new("http://testns", "child"), new("http://testns", "child"));

            internal override void ConfigureMetadata(ElementMetadata.Builder builder)
            {
                base.ConfigureMetadata(builder);
                builder.SetSchema(ElementType);
            }
        }

        /// <summary>
        /// A test for OpenXmlElement.GetOrAddFirstChild.
        /// </summary>
        [Test]
        public async Task GetOrAddFirstChildTest()
        {
            Paragraph p = new();
            var r = p.GetOrAddFirstChild<Run>();
            await Assert.That(r).IsNotNull();
            await Assert.That(p.GetFirstChild<Run>()).IsSameReferenceAs(r);

            var r2 = p.GetOrAddFirstChild<Run>();
            await Assert.That(r2).IsSameReferenceAs(r);
        }

        [Test]
        public async Task IsValidChild_ValidChild_ReturnsTrue()
        {
            // Arrange
            Paragraph parentElement = new();
            Run validChild = new();

            // Act
            var result = parentElement.IsValidChild(validChild);

            // Assert
            await Assert.That(result).IsTrue();
        }

        [Test]
        public async Task IsValidChild_InvalidChild_ReturnsFalse()
        {
            // Arrange
            Paragraph parentElement = new();
            Table invalidChild = new();

            // Act
            var result = parentElement.IsValidChild(invalidChild);

            // Assert
            await Assert.That(result).IsFalse();
        }

        [Test]
        public async Task IsValidChild_NullChild_ReturnsFalse()
        {
            // Arrange
            Paragraph parentElement = new();

            // Act
            var result = parentElement.IsValidChild(null);

            // Assert
            await Assert.That(result).IsFalse();
        }
    }
}
