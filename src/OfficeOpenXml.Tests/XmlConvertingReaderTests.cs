// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using NSubstitute;

namespace OfficeOpenXml.Tests;

public class XmlConvertingReaderTests
{
    const string translationalNamespaceExample1 = "http://purl.oclc.org/ooxml/descriptions/base";
    const string translationalNamespaceExample1Result = "http://descriptions.openxmlformats.org/description/base";
    const string extendedNamespace1 = "http://schemas.openxmlformats.org/wordprocessingml/2006/3/main";
    const string extendedNamespace1Result = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string randomNamespace = "NotKnownNamespace";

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
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1Result, true)]
    [Arguments(randomNamespace, randomNamespace, true)]
    [Arguments(extendedNamespace1, extendedNamespace1, true)]
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1, false)]
    [Arguments(randomNamespace, randomNamespace, false)]
    [Arguments(extendedNamespace1, extendedNamespace1Result, false)]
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
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1Result, XmlNodeType.Attribute, true)]
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1, XmlNodeType.Element, true)]
    [Arguments(randomNamespace, randomNamespace, XmlNodeType.Attribute, true)]
    [Arguments(randomNamespace, randomNamespace, XmlNodeType.Element, true)]
    [Arguments(extendedNamespace1, extendedNamespace1, XmlNodeType.Attribute, true)]
    [Arguments(extendedNamespace1, extendedNamespace1, XmlNodeType.Element, true)]
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1, XmlNodeType.Attribute, false)]
    [Arguments(translationalNamespaceExample1, translationalNamespaceExample1, XmlNodeType.Element, false)]
    [Arguments(randomNamespace, randomNamespace, XmlNodeType.Attribute, false)]
    [Arguments(randomNamespace, randomNamespace, XmlNodeType.Element, false)]
    [Arguments(extendedNamespace1, extendedNamespace1Result, XmlNodeType.Attribute, false)]
    [Arguments(extendedNamespace1, extendedNamespace1, XmlNodeType.Element, false)]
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

    class AccessBaseReader : XmlConvertingReader
    {
        public AccessBaseReader(XmlReader baseReader, bool strictRelationshipFound)
            : base(baseReader, new OpenXmlNamespaceResolver(), strictRelationshipFound)
        {
        }

        public new XmlReader BaseReader => base.BaseReader;
    }
}
