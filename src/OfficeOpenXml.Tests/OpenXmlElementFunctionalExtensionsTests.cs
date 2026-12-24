// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlElementFunctionalExtensionsTests
    {
        private const string NamespaceUriW14 = "http://schemas.microsoft.com/office/word/2010/wordml";


        private static object[] GetElementArray()
 => new object[]
            {
                new Run(new Text("A")),
                new Run(new Text("B")),
            };

        private static List<object> GetElementList() => new List<object>
            {
                new Run(new Text("C")),
                new Run(new Text("D")),
            };

        private static List<object> GetNestedElementList() => new List<object>
            {
                GetElementArray(),
                GetElementList(),
            };


        private static List<OpenXmlAttribute> GetParagraphAttributes()
 => new List<OpenXmlAttribute>
            {
                GetParagraphId(),
                GetTextId(),
            };

        private static OpenXmlAttribute GetParagraphId() => new OpenXmlAttribute("w14", "paraId", NamespaceUriW14, "3BA40FC3");

        private static OpenXmlAttribute GetTextId() => new OpenXmlAttribute("w14", "textId", NamespaceUriW14, "2E22A1BE");

        [Test]
        public async Task With_AttributeList_Success()
        {
            var attributeList = GetParagraphAttributes();

            var paragraph = new Paragraph().With(attributeList);

            await Assert.That((string)paragraph.ParagraphId).IsEqualTo(attributeList[0].Value);
            await Assert.That((string)paragraph.TextId).IsEqualTo(attributeList[1].Value);
            await Assert.That(paragraph.Elements<Run>()).IsEmpty();
        }

        [Test]
        public async Task With_Attribute_Success()
        {
            var attribute = GetParagraphId();

            var paragraph = new Paragraph().With(attribute);

            await Assert.That((string)paragraph.ParagraphId).IsEqualTo(attribute.Value);
            await Assert.That(paragraph.Elements<Run>()).IsEmpty();
        }

        [Test]
        public async Task With_ElementArray_Success()
        {
            var elementArray = GetElementArray();

            var paragraph = new Paragraph().With(elementArray);

            await Assert.That(paragraph.InnerText).IsEqualTo("AB");
            await Assert.That(paragraph.Elements<Run>().Count()).IsEqualTo(2);
        }

        [Test]
        public async Task With_ElementList_Success()
        {
            var elementList = GetElementList();

            var paragraph = new Paragraph().With(elementList);

            await Assert.That(paragraph.InnerText).IsEqualTo("CD");
            await Assert.That(paragraph.Elements<Run>().Count()).IsEqualTo(2);
        }

        [Test]
        public async Task With_ElementToBeCloned_Success()
        {
            // Arrange, creating an element that is attached to a parent element.
            var element = new Run(new Text("A"));
            var parent = new Paragraph(element);

            await Assert.That(parent.InnerText).IsEqualTo("A");

            // Act, creating a Paragraph with the above element, which needs to
            // be cloned.
            var paragraph = new Paragraph().With(element);

            // Assert, demonstrating that the run was cloned and added to our
            // newly created paragraph.
            await Assert.That(paragraph.InnerText).IsEqualTo("A");
            await Assert.That(paragraph.Elements<Run>()).HasSingleItem();
        }

        [Test]
        public async Task With_Element_Success()
        {
            var element = new Run(new Text("A"));

            var paragraph = new Paragraph().With(element);

            await Assert.That(paragraph.InnerText).IsEqualTo("A");
            await Assert.That(paragraph.Elements<Run>()).HasSingleItem();
        }

        [Test]
        public async Task With_Enumerable_Success()
        {
            var enumerable = GetElementArray().Concat(GetElementList());

            var paragraph = new Paragraph().With(enumerable);

            await Assert.That(paragraph.InnerText).IsEqualTo("ABCD");
            await Assert.That(paragraph.Elements<Run>().Count()).IsEqualTo(4);
        }

        [Test]
        public async Task With_NestedElementList_Success()
        {
            var nestedElementList = GetNestedElementList();

            var paragraph = new Paragraph().With(nestedElementList);

            await Assert.That(paragraph.InnerText).IsEqualTo("ABCD");
            await Assert.That(paragraph.Elements<Run>().Count()).IsEqualTo(4);
        }

        [Test]
        public async Task With_NullContent_NothingAdded()
        {
            var paragraph = new Paragraph().With(null);

            await Assert.That(paragraph.InnerText).IsEqualTo(string.Empty);
            await Assert.That(paragraph.Elements<Run>()).IsEmpty();
        }

        [Test]
        public void With_NullOpenXmlElement_ArgumentNullExceptionThrown()
        {
            Paragraph paragraph = null;

            Assert.ThrowsExactly<ArgumentNullException>(() => paragraph.With(new Run()));
        }

        [Test]
        public async Task With_WildMix_Success()
        {
            var attributeList = GetParagraphAttributes();

            // Create paragraph with a w14:paraId attribute and 11 w:r elements.
            var paragraph = new Paragraph().With(
                attributeList,
                new Run(new Text("1:")),    // 1 w:r
                GetElementArray(),          // 2 w:r
                new Run(new Text(",2:")),   // 1 w:r
                GetElementList(),           // 2 w:r
                new Run(new Text(",3:")),   // 1 w:r
                GetNestedElementList());    // 4 w:r

            await Assert.That((string)paragraph.ParagraphId).IsEqualTo(attributeList[0].Value);
            await Assert.That((string)paragraph.TextId).IsEqualTo(attributeList[1].Value);

            await Assert.That(paragraph.InnerText).IsEqualTo("1:AB,2:CD,3:ABCD");
            await Assert.That(paragraph.Elements<Run>().Count()).IsEqualTo(11);
        }
    }
}
