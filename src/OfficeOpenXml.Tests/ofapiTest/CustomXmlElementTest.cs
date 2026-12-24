// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Linq;
using System.Reflection;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class CustomXmlElementTest
    {
        private string uri = "urn:customXmlSample";
        private string element = "elementName";

        /// <summary>
        /// CustomXmlElementTests.
        /// </summary>
        [Test]
        public async Task CustomXmlElementTests()
        {
            var baseType = typeof(CustomXmlElement);
            await Assert.That(baseType.GetTypeInfo().IsAbstract).IsTrue();

            // CustomXmlRuby
            var cxRuby = new CustomXmlRuby();
            await ValidateCustomXmlElement(cxRuby);

            // CustomXmlBlock
            var cxBlock = new CustomXmlBlock();
            await ValidateCustomXmlElement(cxBlock);

            // CustomXmlRow
            var cxRow = new CustomXmlRow();
            await ValidateCustomXmlElement(cxRow);

            // CustomXmlRun
            var cxRun = new CustomXmlRun();
            await ValidateCustomXmlElement(cxRun);

            // CustomXmlCell
            var cxCell = new CustomXmlCell();
            await ValidateCustomXmlElement(cxCell);

            // Test loading and modification on DOM tree
            using (var stream = GetStream(TestFiles.SimpleSdt))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                // find customXml
                var customXml = doc.MainDocumentPart.Document.Descendants<CustomXmlRun>().First();
                await Assert.That(customXml.Element.Value).IsEqualTo("firstName");
                await Assert.That(customXml.Uri).IsNull();
                await Assert.That(customXml.FirstChild.GetType()).IsEqualTo(typeof(Run));
                customXml.Uri = "urn:sampleUri";
                customXml.Append(new Hyperlink());
                await Assert.That(customXml.ChildElements.Count).IsEqualTo(2);
            }
        }

        private async Task ValidateCustomXmlElement(CustomXmlElement e)
        {
            e.Uri = uri;
            e.Element = element;
            await Assert.That(e.Uri).IsNotNull();
            await Assert.That(e.Uri.GetType()).IsEqualTo(typeof(StringValue));
            await Assert.That(e.Uri.Value).IsEqualTo(uri);
            await Assert.That(e.Element).IsNotNull();
            await Assert.That(e.Element.GetType()).IsEqualTo(typeof(StringValue));
            await Assert.That(e.Element.Value).IsEqualTo(element);
        }

        /// <summary>
        /// SdtBaseClassTest
        /// </summary>
        [Test]
        public async Task SdtBaseClassTest()
        {
            var baseType = typeof(SdtElement);
            await Assert.That(baseType.GetTypeInfo().IsAbstract).IsTrue();

            // Test loading and modification
            var sdtRun = new SdtRun();

            using (var stream = GetStream(TestFiles.SimpleSdt))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                // find sdt
                var sdt = doc.MainDocumentPart.Document.Descendants<SdtBlock>().First();

                // get
                await Assert.That(sdt.ChildElements.Count).IsEqualTo(2);
                await Assert.That(sdt.ChildElements[0].GetType()).IsEqualTo(typeof(SdtProperties));
                await Assert.That(sdt.ChildElements[1].GetType()).IsEqualTo(typeof(SdtContentBlock));
                await Assert.That(sdt.ChildElements[0].ChildElements[0].GetType()).IsEqualTo(typeof(SdtAlias));
                await Assert.That((sdt.ChildElements[0].ChildElements[0] as SdtAlias).Val.Value).IsEqualTo("SDT1");

                // set
                var contentRun = sdt.ChildElements[1] as SdtContentBlock;
                contentRun.Append(new Paragraph());

                await Assert.That(contentRun.ChildElements.Last().GetType()).IsEqualTo(typeof(Paragraph));
            }
        }
    }
}
