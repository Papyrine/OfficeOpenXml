// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class XmlPathTest
    {
        [Test]
        public async Task GetXPathTest1()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);

            await AssertNamespace(XmlPath.GetXPath(p), @"/w:body[1]/w:p[1]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        }

        [Test]
        public async Task GetXPathTest2()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);

            await AssertNamespace(XmlPath.GetXPath(p.FirstChild), @"/w:body[1]/w:p[1]/w:r[1]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        }

        [Test]
        public async Task GetXPathTest3()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());

            await AssertNamespace(XmlPath.GetXPath(p.FirstChild.NextSibling()), @"/w:body[1]/w:p[2]/w:bookmarkEnd[1]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        }

        [Test]
        public async Task GetXPathTest4()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());

            await AssertNamespace(XmlPath.GetXPath(p.LastChild), @"/w:body[1]/w:p[2]/w:r[2]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        }

        [Test]
        public async Task GetXPathTest5()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());
            var r = p.LastChild;
            var unknown1 = p.PrependChild(new OpenXmlUnknownElement("my:test", "http://my"));

            await AssertNamespace(XmlPath.GetXPath(unknown1), @"/w:body[1]/w:p[2]/my:test[1]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
                new NS("my", "http://my"));
        }

        [Test]
        public async Task GetXPathTest6()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());
            var r = p.LastChild;
            var unknown1 = p.PrependChild(new OpenXmlUnknownElement("my:test", "http://my"));
            var unknown2 = p.AppendChild(new OpenXmlUnknownElement("my:test", "http://my"));

            await AssertNamespace(XmlPath.GetXPath(unknown2), @"/w:body[1]/w:p[2]/my:test[2]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
                new NS("my", "http://my"));
        }

        [Test]
        public async Task GetXPathTest7()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());
            var r = p.LastChild;
            var unknown1 = p.PrependChild(new OpenXmlUnknownElement("my:test", "http://my"));
            var unknown2 = p.AppendChild(new OpenXmlUnknownElement("my:test", "http://my"));
            var miscNode = p.AppendChild(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"));

            await AssertNamespace(XmlPath.GetXPath(miscNode), @"/w:body[1]/w:p[2]/<!-- comment -->",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        }

        [Test]
        public async Task GetXPathTest8()
        {
            var p = new Paragraph(new Run(), new BookmarkEnd(), new Run());
            var body = new Body(p);
            body.PrependChild(new Paragraph());
            var r = p.LastChild;
            var unknown1 = p.PrependChild(new OpenXmlUnknownElement("my:test", "http://my"));
            var unknown2 = p.AppendChild(new OpenXmlUnknownElement("my:test", "http://my"));

            await AssertNamespace(XmlPath.GetXPath(r), @"/w:body[1]/w:p[2]/w:r[2]",
                new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));

            using (var stream = new MemoryStream())
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart();
                doc.MainDocumentPart.Document = new Document(body);
                await AssertNamespace(XmlPath.GetXPath(r), doc.MainDocumentPart.Uri, @"/w:document[1]/w:body[1]/w:p[2]/w:r[2]",
                    new NS("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
            }
        }

        private readonly struct NS
        {
            public NS(string prefix, string ns)
            {
                Prefix = prefix;
                Namespace = ns;
            }

            public string Prefix { get; }

            public string Namespace { get; }

            public KeyValuePair<string, string> ToPair() => new KeyValuePair<string, string>(Prefix, Namespace);
        }

        private static async Task AssertNamespace(XmlPath xmlPath, string uri, params NS[] namespaces) => await AssertNamespace(xmlPath, null, uri, namespaces);

        private static async Task AssertNamespace(XmlPath xmlPath, Uri partUri, string uri, params NS[] namespaces)
        {
            await Assert.That(xmlPath.PartUri).IsEqualTo(partUri);
            await Assert.That(xmlPath.XPath).IsEqualTo(uri);

            var actualNamespaces = xmlPath.Namespaces.GetNamespacesInScope(XmlNamespaceScope.Local);

            await Assert.That(actualNamespaces.Count).IsEqualTo(namespaces.Length);

            foreach (var name in namespaces)
            {
                await Assert.That(actualNamespaces).Contains(name.ToPair());
            }
        }
    }
}
