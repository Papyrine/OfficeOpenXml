// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Xml;
using DocumentFormat.OpenXml.Features;
using NSubstitute;

namespace DocumentFormat.OpenXml.Tests
{
    public class XmlConvertingReaderTests
    {
        private const string TranslationalNamespaceExample1 = "http://purl.oclc.org/ooxml/descriptions/base";
        private const string TranslationalNamespaceExample1Result = "http://descriptions.openxmlformats.org/description/base";
        private const string ExtendedNamespace1 = "http://schemas.openxmlformats.org/wordprocessingml/2006/3/main";
        private const string ExtendedNamespace1Result = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string RandomNamespace = "NotKnownNamespace";

        [Test]
        public void ThrowsOnNullReader()
        {
            Assert.ThrowsExactly<ArgumentNullException>("baseReader", () => new XmlConvertingReader(null, null, true));
            Assert.ThrowsExactly<ArgumentNullException>("baseReader", () => new XmlConvertingReader(null, null, false));
        }

        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public async Task SetsProperties(bool strictRelationshipFound)
        {
            using (var baseReader = Substitute.For<XmlReader>())
            using (var reader = new AccessBaseReader(baseReader, strictRelationshipFound))
            {
                await Assert.That(reader.BaseReader).IsSameReferenceAs(baseReader);
                await Assert.That(reader.StrictRelationshipFound).IsEqualTo(strictRelationshipFound);
            }
        }

        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public void DelegatesCallClose(bool strictRelationshipFound)
        {
            using (var baseReader = Substitute.For<XmlReader>())
            using (var reader = new XmlConvertingReader(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound))
            {
                reader.Close();
                baseReader.Received(1).Close();
            }
        }

        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public void DelegatesCallDispose(bool strictRelationshipFound)
        {
            using (var baseReader = Substitute.For<XmlReader>())
            using (var reader = new XmlConvertingReader(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound))
            {
                ((IDisposable)reader).Dispose();
                ((IDisposable)baseReader).Received(1).Dispose();

                baseReader.ClearReceivedCalls();
                reader.Dispose();
                baseReader.Received(1).Dispose();
            }
        }

        [Test]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1Result, true)]
        [Arguments(RandomNamespace, RandomNamespace, true)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1, true)]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1, false)]
        [Arguments(RandomNamespace, RandomNamespace, false)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1Result, false)]
        public async Task NamespaceUriIsHandled(string baseNamespaceUri, string expectedNamespaceUri, bool strictRelationshipFound)
        {
            using (var baseReader = Substitute.For<XmlReader>())
            using (var reader = new XmlConvertingReader(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound))
            {
                baseReader.NamespaceURI.Returns(baseNamespaceUri);

                await Assert.That(reader.NamespaceURI).IsEqualTo(expectedNamespaceUri);
            }
        }

        [Test]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1Result, XmlNodeType.Attribute, true)]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1, XmlNodeType.Element, true)]
        [Arguments(RandomNamespace, RandomNamespace, XmlNodeType.Attribute, true)]
        [Arguments(RandomNamespace, RandomNamespace, XmlNodeType.Element, true)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1, XmlNodeType.Attribute, true)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1, XmlNodeType.Element, true)]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1, XmlNodeType.Attribute, false)]
        [Arguments(TranslationalNamespaceExample1, TranslationalNamespaceExample1, XmlNodeType.Element, false)]
        [Arguments(RandomNamespace, RandomNamespace, XmlNodeType.Attribute, false)]
        [Arguments(RandomNamespace, RandomNamespace, XmlNodeType.Element, false)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1Result, XmlNodeType.Attribute, false)]
        [Arguments(ExtendedNamespace1, ExtendedNamespace1, XmlNodeType.Element, false)]
        public async Task StrictTranslationAppliesToValue(string baseValue, string expectedValue, XmlNodeType nodeType, bool strictRelationshipFound)
        {
            using (var baseReader = Substitute.For<XmlReader>())
            using (var reader = new XmlConvertingReader(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound))
            {
                baseReader.Value.Returns(baseValue);
                baseReader.NodeType.Returns(nodeType);

                await Assert.That(reader.Value).IsEqualTo(expectedValue);
            }
        }

        private class AccessBaseReader : XmlConvertingReader
        {
            public AccessBaseReader(XmlReader baseReader, bool strictRelationshipFound)
                : base(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound)
            {
            }

            public new XmlReader BaseReader => base.BaseReader;
        }
    }
}
