// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for OpenXmlElementTest and is intended
    /// to contain all OpenXmlElementTest Unit Tests
    /// </summary>
    public class OpenXmlElementTest
    {
        /// <summary>
        /// A test for RemoveAttribute
        /// </summary>
        [Test]
        public async Task GetAttributeTest()
        {
            var paragraph = new FooterReference();

            // OpenXmlAttribute target = paragraph.GetAttribute("type", null);
            // Assert.Null(target);
            OpenXmlAttribute target;

            // target = paragraph.GetAttribute("type", paragraph.NamespaceURI);
            // Assert.Null(target);

            // 2 predefined attributes
            paragraph.Type = HeaderFooterValues.Default;
            paragraph.Id = "1";

            // 1 extended attribute
            var openXmlAttribute = new OpenXmlAttribute("test", "attribute", "http://test", "true");
            paragraph.SetAttribute(openXmlAttribute);

            target = paragraph.GetAttribute(openXmlAttribute.LocalName, openXmlAttribute.NamespaceUri);

#pragma warning disable xUnit2005 // Do not use identity check on value type
            await Assert.That(target).IsNotSameReferenceAs(openXmlAttribute);
#pragma warning restore xUnit2005 // Do not use identity check on value type
            await Assert.That(target.NamespaceUri).IsEqualTo(openXmlAttribute.NamespaceUri);
            await Assert.That(target.LocalName).IsEqualTo(openXmlAttribute.LocalName);
            await Assert.That(target.Prefix).IsEqualTo(openXmlAttribute.Prefix);
            await Assert.That(target.Value).IsEqualTo(openXmlAttribute.Value);

            target = paragraph.GetAttribute("type", paragraph.NamespaceUri);
            await Assert.That(target.NamespaceUri).IsEqualTo(paragraph.NamespaceUri);
            await Assert.That(target.LocalName).IsEqualTo("type");
            await Assert.That(target.Prefix).IsEqualTo("w");
            await Assert.That(target.Value).IsEqualTo(paragraph.Type.InnerText);
        }

        /// <summary>
        /// A test for RemoveAttribute
        /// </summary>
        [Test]
        public async Task RemoveAttributeTest()
        {
            // create an element to hold 3 attributes
            var target = new FooterReference();

            await Assert.That(target.HasAttributes).IsFalse();
            await Assert.That(target.GetAttributes()).IsEmpty();
            await Assert.That(target.ExtendedAttributes).IsEmpty();

            await Assert.That(target.Type).IsNull();
            await Assert.That(target.Id).IsNull();

            // 2 predefined attributes
            target.Type = HeaderFooterValues.Default;
            target.Id = "1";

            // 1 extended attribute
            var openXmlAttribute = new OpenXmlAttribute("test", "attribute", "http://test", "true");
            target.SetAttribute(openXmlAttribute);

            await Assert.That(target.HasAttributes).IsTrue();
            await Assert.That(target.GetAttributes().Count).IsEqualTo(3);
            await Assert.That(target.ExtendedAttributes).HasSingleItem();

            await Assert.That(target.Type).IsNotNull();
            await Assert.That(target.Type.HasValue).IsTrue();
            await Assert.That(target.Type.Value).IsEqualTo(HeaderFooterValues.Default);
            await Assert.That((HeaderFooterValues)target.Type).IsEqualTo(HeaderFooterValues.Default);

            await Assert.That(target.Id).IsNotNull();
            await Assert.That((string)target.Id).IsEqualTo("1");

            // Remove the custom attribute
            target.RemoveAttribute(openXmlAttribute.LocalName, openXmlAttribute.NamespaceUri);
            await Assert.That(target.HasAttributes).IsTrue();
            await Assert.That(target.GetAttributes().Count).IsEqualTo(2);
            await Assert.That(target.ExtendedAttributes).IsEmpty();

            await Assert.That(target.Type).IsNotNull();
            await Assert.That(target.Type.HasValue).IsTrue();
            await Assert.That(target.Type.Value).IsEqualTo(HeaderFooterValues.Default);
            await Assert.That((HeaderFooterValues)target.Type).IsEqualTo(HeaderFooterValues.Default);

            await Assert.That(target.Id).IsNotNull();
            await Assert.That((string)target.Id).IsEqualTo("1");

            // remove the .Id
            openXmlAttribute = target.GetAttributes()[1];
            target.RemoveAttribute(openXmlAttribute.LocalName, openXmlAttribute.NamespaceUri);
            await Assert.That(target.HasAttributes).IsTrue();
            await Assert.That(target.GetAttributes()).HasSingleItem();
            await Assert.That(target.ExtendedAttributes).IsEmpty();

            await Assert.That(target.Type).IsNotNull();
            await Assert.That(target.Type.HasValue).IsTrue();
            await Assert.That(target.Type.Value).IsEqualTo(HeaderFooterValues.Default);
            await Assert.That((HeaderFooterValues)target.Type).IsEqualTo(HeaderFooterValues.Default);

            await Assert.That(target.Id).IsNull();

            // remove the .Type
            openXmlAttribute = target.GetAttributes()[0];
            target.RemoveAttribute(openXmlAttribute.LocalName, openXmlAttribute.NamespaceUri);
            await Assert.That(target.HasAttributes).IsFalse();
            await Assert.That(target.GetAttributes()).IsEmpty();
            await Assert.That(target.ExtendedAttributes).IsEmpty();

            await Assert.That(target.Type).IsNull();
            await Assert.That(target.Id).IsNull();
        }

        /// <summary>
        /// A test for Descendants, Ancestors, ElementsBefore, ElementsAfter, IsBefore, IsAfter
        /// </summary>
        [Test]
        public async Task OpenXmlElementTraversingMethodsTest()
        {
            var para = new Paragraph();
            var r1 = para.AppendChild(new Run());
            var b1 = r1.AppendChild(new RunProperties()).AppendChild(new Bold());
            var t1 = r1.AppendChild(new Text());

            var r2 = para.AppendChild(new Run());
            r2.AppendChild(new Text());

            var r3 = para.AppendChild(new Run());

            await Assert.That(para.Descendants().Count()).IsEqualTo(7);
            await Assert.That(r1.Descendants().Count()).IsEqualTo(3);
            await Assert.That(r2.Descendants()).HasSingleItem();
            await Assert.That(r3.Descendants()).IsEmpty();

            await Assert.That(para.Descendants().First()).IsSameReferenceAs(r1);
            await Assert.That(para.Descendants().ElementAt(2)).IsSameReferenceAs(b1);
            await Assert.That(para.Descendants().ElementAt(3)).IsSameReferenceAs(t1);
            await Assert.That(para.Descendants().ElementAt(4)).IsSameReferenceAs(r2);
            await Assert.That(para.Descendants().Last()).IsSameReferenceAs(r3);

            // ancestors
            await Assert.That(para.Ancestors()).IsEmpty();
            await Assert.That(para.Ancestors<Body>()).IsEmpty();
            await Assert.That(r1.Ancestors()).HasSingleItem();
            await Assert.That(r1.Ancestors<Paragraph>()).HasSingleItem();
            await Assert.That(r1.Ancestors<Body>()).IsEmpty();
            await Assert.That(r3.Ancestors()).HasSingleItem();
            await Assert.That(r3.Ancestors<Paragraph>()).HasSingleItem();
            await Assert.That(r3.Ancestors<Body>()).IsEmpty();
            await Assert.That(t1.Ancestors().Count()).IsEqualTo(2);
            await Assert.That(t1.Ancestors<Paragraph>()).HasSingleItem();
            await Assert.That(t1.Ancestors<Body>()).IsEmpty();
            await Assert.That(b1.Ancestors().Count()).IsEqualTo(3);
            await Assert.That(b1.Ancestors<Paragraph>()).HasSingleItem();
            await Assert.That(b1.Ancestors<Run>()).HasSingleItem();
            await Assert.That(b1.Ancestors<RunProperties>()).HasSingleItem();
            await Assert.That(b1.Ancestors<Body>()).IsEmpty();

            await Assert.That(r1.Ancestors().First()).IsSameReferenceAs(para);
            await Assert.That(r1.Ancestors<Paragraph>().First()).IsSameReferenceAs(para);
            await Assert.That(t1.Ancestors().First()).IsSameReferenceAs(r1);
            await Assert.That(t1.Ancestors().Last()).IsSameReferenceAs(para);
            await Assert.That(t1.Ancestors<Run>().First()).IsSameReferenceAs(r1);
            await Assert.That(t1.Ancestors<Paragraph>().First()).IsSameReferenceAs(para);
            await Assert.That(b1.Ancestors().Last()).IsSameReferenceAs(para);
            await Assert.That(b1.Ancestors().ElementAt(1)).IsSameReferenceAs(r1);

            // IsBefore() / IsAfter()
            await Assert.That(para.IsBefore(para)).IsFalse();
            await Assert.That(para.IsAfter(para)).IsFalse();
            await Assert.That(r2.IsBefore(r2)).IsFalse();
            await Assert.That(r2.IsAfter(r2)).IsFalse();

            await Assert.That(para.IsBefore(r1)).IsTrue();
            await Assert.That(para.IsAfter(r1)).IsFalse();
            await Assert.That(para.IsBefore(b1)).IsTrue();
            await Assert.That(para.IsAfter(b1)).IsFalse();
            await Assert.That(r1.IsBefore(para)).IsFalse();
            await Assert.That(r1.IsAfter(para)).IsTrue();
            await Assert.That(r1.IsBefore(para)).IsFalse();
            await Assert.That(r1.IsAfter(para)).IsTrue();

            await Assert.That(r1.IsBefore(r2)).IsTrue();
            await Assert.That(r1.IsAfter(r2)).IsFalse();
            await Assert.That(r3.IsBefore(r1)).IsFalse();
            await Assert.That(r3.IsAfter(r1)).IsTrue();
            await Assert.That(b1.IsAfter(r2)).IsFalse();
            await Assert.That(b1.IsBefore(r2)).IsTrue();

            await Assert.That(r1.IsBefore(b1)).IsTrue();
            await Assert.That(r1.IsAfter(b1)).IsFalse();
            await Assert.That(b1.IsAfter(r1)).IsTrue();
            await Assert.That(b1.IsBefore(r1)).IsFalse();

            var p2 = new Paragraph();
            var p2r1 = p2.AppendChild(new Run());

            await Assert.That(p2.IsBefore(para)).IsFalse();
            await Assert.That(p2.IsAfter(para)).IsFalse();
            await Assert.That(p2r1.IsAfter(para)).IsFalse();
            await Assert.That(p2r1.IsBefore(para)).IsFalse();

            // ElementsBefore / ElementsAfter
            await Assert.That(para.ElementsBefore().Any()).IsFalse();
            await Assert.That(para.ElementsAfter().Any()).IsFalse();
            await Assert.That(r1.ElementsAfter().Any()).IsTrue();
            await Assert.That(r1.ElementsBefore().Any()).IsFalse();
            await Assert.That(r3.ElementsAfter().Any()).IsFalse();
            await Assert.That(r3.ElementsBefore().Any()).IsTrue();
            await Assert.That(r2.ElementsAfter().Any()).IsTrue();
            await Assert.That(r2.ElementsBefore().Any()).IsTrue();
            await Assert.That(r3.ElementsBefore().First()).IsSameReferenceAs(r1);
            await Assert.That(r3.ElementsBefore().Last()).IsSameReferenceAs(r2);
            await Assert.That(r1.ElementsAfter().First()).IsSameReferenceAs(r2);
            await Assert.That(r1.ElementsAfter().Last()).IsSameReferenceAs(r3);
            await Assert.That(b1.ElementsBefore().Any()).IsFalse();
            await Assert.That(b1.ElementsAfter().Any()).IsFalse();
        }

        /// <summary>
        /// A test for OpenXmlElement.InnerXml
        /// </summary>
        [Test]
        public async Task InnerXmlTest()
        {
            var paragraphOuterXml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphInnerXml = "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r>";
            var run1Text = "Run Text.";
            var run2Text = "Run 2.";

            var p = new Paragraph(new Run(new Text(run1Text), new Text(run2Text)));
            p.RsidParagraphProperties = "001";

            await Assert.That(p.OuterXml).IsEqualTo(paragraphOuterXml);
            await Assert.That(p.InnerXml).IsEqualTo(paragraphInnerXml);
            await Assert.That(p.InnerText).IsEqualTo(run1Text + run2Text);

            var fontSize = new FontSize();
            fontSize.Val = "12"; // change from UInt64 to UInt32 according to deviation bug $14199

            await Assert.That(fontSize.InnerXml).IsEqualTo(string.Empty);
            await Assert.That(fontSize.InnerText).IsEqualTo(string.Empty);

            p = new Paragraph();
            p.InnerXml = paragraphInnerXml;
            p.RsidParagraphProperties = "001";

            // make sure elements are fully populated.
            var r1 = p.FirstChild.FirstChild;
            var r2 = r1.NextSibling();

            await Assert.That(r1.InnerText).IsEqualTo(run1Text);
            await Assert.That(r2.InnerText).IsEqualTo(run2Text);

            var newOuter = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            await Assert.That(p.OuterXml).IsEqualTo(newOuter);
            await Assert.That(p.InnerXml).IsEqualTo(paragraphInnerXml);
            await Assert.That(p.InnerText).IsEqualTo(run1Text + run2Text);

            p = new Paragraph(paragraphOuterXml);

            // Since the element is initialized with outer xml, namespaces will already be tracked, and thus will be listed first
            await Assert.That(p.OuterXml).IsEqualTo(paragraphOuterXml);
            await Assert.That(p.InnerXml).IsEqualTo(paragraphInnerXml);
            await Assert.That(p.InnerText).IsEqualTo(run1Text + run2Text);
        }

        /// <summary>
        /// A test for OpenXmlElement.RemoveAllChildren
        /// </summary>
        [Test]
        public async Task RemoveElementTest()
        {
            var para = new Paragraph();
            var r1 = para.AppendChild(new Run());
            var b1 = r1.AppendChild(new RunProperties()).AppendChild(new Bold());
            var t1 = r1.AppendChild(new Text());

            var bkStart = para.AppendChild(new BookmarkStart());

            var r2 = para.AppendChild(new Run());
            r2.AppendChild(new Text());

            var bkEnd = para.AppendChild(new BookmarkEnd());

            var r3 = para.AppendChild(new Run());

            t1.Remove();
            await Assert.That(r1.ChildElements).HasSingleItem();
            await Assert.That(t1.Parent).IsNull();
            await Assert.That(r1.FirstChild).IsNotNull();
            await Assert.That(r1.LastChild).IsNotNull();

            r1.RemoveAllChildren<Text>(); // should do nothing
            await Assert.That(r1.FirstChild).IsNotNull();
            await Assert.That(r1.LastChild).IsNotNull();

            r1.RemoveAllChildren<RunProperties>();
            await Assert.That(r1.FirstChild).IsNull();
            await Assert.That(r1.LastChild).IsNull();

            para.RemoveAllChildren<BookmarkStart>();
            await Assert.That(bkStart.Parent).IsNull();

            para.RemoveAllChildren<Run>();
            await Assert.That(para.FirstChild).IsSameReferenceAs(bkEnd);
            await Assert.That(para.LastChild).IsSameReferenceAs(bkEnd);

            para.RemoveAllChildren<Run>(); // should do nothing
            await Assert.That(para.FirstChild).IsSameReferenceAs(bkEnd);
            await Assert.That(para.LastChild).IsSameReferenceAs(bkEnd);
        }

        /// <summary>
        /// A test for OpenXmlElement.RemoveAllChildren
        /// </summary>
        [Test]
        public async Task InsertElementTest()
        {
            var para = new Paragraph();
            var r1 = new Run();
            var r2 = new Run();
            var r3 = new Run();

            para.InsertAt(r1, 0);
            para.InsertAt(r3, 1);
            para.InsertAt(r2, 1);

            await Assert.That(para.FirstChild).IsSameReferenceAs(r1);
            await Assert.That(r1.NextSibling()).IsSameReferenceAs(r2);
            await Assert.That(para.LastChild).IsSameReferenceAs(r3);

            var pPr = new ParagraphProperties();
            r1.InsertBeforeSelf(pPr);
            await Assert.That(para.FirstChild).IsSameReferenceAs(pPr);
            await Assert.That(pPr.NextSibling()).IsSameReferenceAs(r1);
            await Assert.That(r1.PreviousSibling()).IsSameReferenceAs(pPr);

            var bkStart = new BookmarkStart();

            r1.InsertAfterSelf(bkStart);
            await Assert.That(r1.NextSibling()).IsSameReferenceAs(bkStart);
            await Assert.That(bkStart.PreviousSibling()).IsSameReferenceAs(r1);
        }

        /// <summary>
        /// A test for OpenXmlElement.RemoveAllChildren
        /// </summary>
        [Test]
        public async Task SiblingTest()
        {
            var para = new Paragraph();
            var r1 = para.AppendChild(new Run());
            var b1 = r1.AppendChild(new RunProperties()).AppendChild(new Bold());
            var t1 = r1.AppendChild(new Text());

            var bkStart = para.AppendChild(new BookmarkStart());

            var r2 = para.AppendChild(new Run());
            r2.AppendChild(new Text());

            var bkEnd = para.AppendChild(new BookmarkEnd());

            var r3 = para.AppendChild(new Run());

            await Assert.That(para.PreviousSibling<Paragraph>()).IsNull();
            await Assert.That(r1.PreviousSibling<BookmarkStart>()).IsNull();
            await Assert.That(bkStart.PreviousSibling<Run>()).IsSameReferenceAs(r1);
            await Assert.That(r2.PreviousSibling<BookmarkStart>()).IsSameReferenceAs(bkStart);
            await Assert.That(bkEnd.PreviousSibling<BookmarkStart>()).IsSameReferenceAs(bkStart);
            await Assert.That(r3.PreviousSibling<BookmarkStart>()).IsSameReferenceAs(bkStart);

            await Assert.That(para.NextSibling<Paragraph>()).IsNull();
            await Assert.That(r2.NextSibling<BookmarkStart>()).IsNull();
            await Assert.That(bkStart.NextSibling<Run>()).IsSameReferenceAs(r2);
            await Assert.That(r1.NextSibling<BookmarkEnd>()).IsSameReferenceAs(bkEnd);
            await Assert.That(bkStart.NextSibling<BookmarkEnd>()).IsSameReferenceAs(bkEnd);
            await Assert.That(r2.NextSibling<BookmarkEnd>()).IsSameReferenceAs(bkEnd);
        }

        /// <summary>
        /// A test for OpenXmlElement
        /// </summary>
        [Test]
        public async Task PrefixTest()
        {
            var target = new DocumentFormat.OpenXml.Vml.Wordprocessing.TextWrap();

            await Assert.That(target.NamespaceUri).IsEqualTo("urn:schemas-microsoft-com:office:word");
            await Assert.That(target.Prefix).IsEqualTo("w10");
            await Assert.That(target.LocalName).IsEqualTo("wrap");
        }

        [Test]
        public async Task DefaultOpenXmlAttributeTest()
        {
            var target = default(OpenXmlAttribute);
            var other = default(OpenXmlAttribute);

            await Assert.That(other).IsEqualTo(target);
            await Assert.That(target.Equals(other)).IsTrue();
            await Assert.That(target.Equals((object)other)).IsTrue();
            await Assert.That(Equals(target, other)).IsTrue();
            await Assert.That(other.GetHashCode()).IsEqualTo(target.GetHashCode());
        }

        [Test]
        public async Task OpenXmlAttributeTest()
        {
            var target = new OpenXmlAttribute("test", "http://test", "test", "value");
            var other = new OpenXmlAttribute("test", "http://test", "test", "value");

            await Assert.That(other).IsEqualTo(target);
            await Assert.That(target.Equals(other)).IsTrue();
            await Assert.That(target.Equals((object)other)).IsTrue();
            await Assert.That(Equals(target, other)).IsTrue();
            await Assert.That(other.GetHashCode()).IsEqualTo(target.GetHashCode());
        }

        [Test]
        public async Task OpenXmlAttributeTestDifferentValues()
        {
            var target = new OpenXmlAttribute("test", "http://test", "test", "value");
            var other = new OpenXmlAttribute("test", "http://test", "test", "other");

            await Assert.That(other).IsNotEqualTo(target);
            await Assert.That(target.Equals(other)).IsFalse();
            await Assert.That(target.Equals((object)other)).IsFalse();
            await Assert.That(Equals(target, other)).IsFalse();
            await Assert.That(other.GetHashCode()).IsNotEqualTo(target.GetHashCode());
        }

        [Test]
        public async Task OpenXmlAttributeTestDifferentPrefix()
        {
            var target = new OpenXmlAttribute("test", "http://test", "test", "value");
            var other = new OpenXmlAttribute("t", "http://test", "test", "value");

            await Assert.That(other).IsNotEqualTo(target);
            await Assert.That(target.Equals(other)).IsFalse();
            await Assert.That(target.Equals((object)other)).IsFalse();
            await Assert.That(Equals(target, other)).IsFalse();
            await Assert.That(other.GetHashCode()).IsNotEqualTo(target.GetHashCode());
        }

        /// <summary>
        /// A test for OpenXmlLeafElement.InnerXml
        /// </summary>
        [Test]
        public async Task LeafElementInnerXmlTest()
        {
            var paragraphOuterXml = "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"><w:pPr><w:wordWrap w:val=\"off\"><invalidElement /></w:wordWrap><w:jc w:val=\"right\" /></w:pPr><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var paragraphInnerXml = "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:wordWrap w:val=\"off\"><invalidElement /></w:wordWrap><w:jc w:val=\"right\" /></w:pPr><w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r>";
            var wordWrapInnerText = "<invalidElement />";

            var p = new Paragraph(paragraphOuterXml);
            var pPr = (ParagraphProperties)p.FirstChild;

            await Assert.That(p.OuterXml).IsEqualTo(paragraphOuterXml);
            await Assert.That(p.InnerXml).IsEqualTo(paragraphInnerXml);
            await Assert.That(pPr.WordWrap.InnerXml).IsEqualTo(wordWrapInnerText);
            await Assert.That(pPr.Justification.InnerXml).IsEqualTo(string.Empty);

            pPr.WordWrap.InnerXml = string.Empty;
            await Assert.That(pPr.WordWrap.InnerXml).IsEqualTo(string.Empty);

            pPr.WordWrap.InnerXml = null;
            await Assert.That(pPr.WordWrap.InnerXml).IsEqualTo(string.Empty);
        }

        /// <summary>
        /// A test for OpenXmlLeafTextElement.InnerXml
        /// </summary>
        [Test]
        public async Task LeafTextElementInnerXmlTest()
        {
            var paragraphOuterXml = "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"><w:r><w:t>Run Text.</w:t><w:t>Text 2.<invalidElement /></w:t></w:r></w:p>";
            var paragraphInnerXml = "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t>Run Text.</w:t><w:t>Text 2.<invalidElement /></w:t></w:r>";
            var text1Text = "Run Text.";
            var text2Text = "Text 2.";
            var text2InnerXml = "Text 2.<invalidElement />";

            var p = new Paragraph(paragraphOuterXml);
            var text1 = (Text)p.FirstChild.FirstChild;
            var text2 = (Text)p.FirstChild.LastChild;

            await Assert.That(text1.InnerXml).IsEqualTo(text1Text);
            await Assert.That(text1.Text).IsEqualTo(text1Text);
            await Assert.That(text2.Text).IsEqualTo(text2Text);
            await Assert.That(text2.InnerXml).IsEqualTo(text2InnerXml);
            await Assert.That(p.OuterXml).IsEqualTo(paragraphOuterXml);
            await Assert.That(p.InnerXml).IsEqualTo(paragraphInnerXml);

            text2.InnerXml = string.Empty;
            await Assert.That(text2.Text).IsEqualTo(text2Text);

            text2.InnerXml = null;
            await Assert.That(text2.Text).IsEqualTo(text2Text);
        }

        /// <summary>
        /// A test for Clone.
        /// </summary>
        [Test]
        public async Task ElementCloneTest()
        {
            using (var stream = GetStream(TestFiles.Mcdoc))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                // Shallow clone the body, which doesn't have attributes
                var body = doc.MainDocumentPart.Document.Body;
                var clonedBody = body.CloneNode(false);
                await Assert.That(clonedBody.HasChildren).IsFalse();
                await Assert.That(clonedBody.HasAttributes).IsEqualTo(body.HasAttributes); // Cloned Body has no attributes.
                await Assert.That(clonedBody.ExtendedAttributes.Count()).IsEqualTo(body.ExtendedAttributes.Count());

                // Shallow clone the first paragraph, which has attributes
                var paragraph = body.Descendants<Paragraph>().First();
                var clonedParagraph = paragraph.CloneNode(false);
                await Assert.That(clonedParagraph.HasChildren).IsFalse();
                await Assert.That(clonedParagraph.HasAttributes).IsTrue();
                await Assert.That(clonedParagraph.ParsedState.Attributes.Length).IsEqualTo(paragraph.ParsedState.Attributes.Length);
                await Assert.That(clonedParagraph.ExtendedAttributes.Count()).IsEqualTo(paragraph.ExtendedAttributes.Count());

                // Deep clone the document
                var clonedDocument = doc.MainDocumentPart.Document.CloneNode(true);
                await Assert.That(clonedDocument.HasChildren).IsTrue();
                await Assert.That(clonedDocument.ChildElements.Count).IsEqualTo(doc.MainDocumentPart.Document.ChildElements.Count);
                await Assert.That(clonedDocument.Descendants().Count()).IsEqualTo(doc.MainDocumentPart.Document.Descendants().Count());
                var docEnumerator = doc.MainDocumentPart.Document.Descendants().GetEnumerator();
                foreach (var elem in clonedDocument.Descendants())
                {
                    await Assert.That(docEnumerator.MoveNext()).IsTrue();
                    var curElem = docEnumerator.Current;
                    await Assert.That(elem.GetType()).IsEqualTo(curElem.GetType());
                    await Assert.That(elem.NamespaceUri).IsEqualTo(curElem.NamespaceUri);
                    await Assert.That(elem.XmlQualifiedName).IsEqualTo(curElem.XmlQualifiedName);
                    await Assert.That(elem.ParsedState.Attributes.Length).IsEqualTo(curElem.ParsedState.Attributes.Length);

                    await Assert.That(elem.ExtendedAttributes.Count()).IsEqualTo(curElem.ExtendedAttributes.Count());
                    var a1 = curElem.ExtendedAttributes.ToArray();
                    var a2 = elem.ExtendedAttributes.ToArray();
                    for (var i = 0; i < a1.Length; i++)
                    {
                        await Assert.That(a2[i].NamespaceUri).IsEqualTo(a1[i].NamespaceUri);
                        await Assert.That(a2[i].LocalName).IsEqualTo(a1[i].LocalName);
                        await Assert.That(a2[i].Value).IsEqualTo(a1[i].Value);
                    }

                    await Assert.That(elem.MCAttributes is null).IsEqualTo(curElem.MCAttributes is null);
                    if (curElem is OpenXmlLeafTextElement)
                    {
                        await Assert.That(((OpenXmlLeafTextElement)elem).Text).IsEqualTo(((OpenXmlLeafTextElement)curElem).Text);
                    }
                }

                // Deep clone the unknown element
                var unknown = doc.MainDocumentPart.Document.Descendants<OpenXmlUnknownElement>().Where(e => e.LocalName == "wsp").First();
                var clonedUnknown = unknown.CloneNode(true);
                await Assert.That(clonedUnknown.OuterXml).IsEqualTo(unknown.OuterXml);

                // Clone the OpenXmlMiscNode
                var miscNode = new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- my comment -->");
                var clonedMiscNode = miscNode.CloneNode(true) as OpenXmlMiscNode;
                await Assert.That(clonedMiscNode).IsNotNull();
                await Assert.That(clonedMiscNode.XmlNodeType).IsEqualTo(miscNode.XmlNodeType);
                await Assert.That(clonedMiscNode.OuterXml).IsEqualTo(miscNode.OuterXml);

                // Shallow clone mc element
                var acb = body.Descendants<AlternateContent>().First();
                acb.MCAttributes = new MarkupCompatibilityAttributes();
                acb.MCAttributes.Ignorable = "w14";
                acb.MCAttributes.MustUnderstand = "wp";
                acb.MCAttributes.PreserveAttributes = "a";
                acb.MCAttributes.PreserveElements = "w14";
                acb.MCAttributes.ProcessContent = "wp";
                var clonedAcb = acb.CloneNode(false);
                await Assert.That(clonedAcb.MCAttributes).IsNotNull();
                await Assert.That(clonedAcb.MCAttributes.Ignorable.Value).IsEqualTo(acb.MCAttributes.Ignorable.Value);
                await Assert.That(clonedAcb.MCAttributes.MustUnderstand.Value).IsEqualTo(acb.MCAttributes.MustUnderstand.Value);
                await Assert.That(clonedAcb.MCAttributes.PreserveAttributes.Value).IsEqualTo(acb.MCAttributes.PreserveAttributes.Value);
                await Assert.That(clonedAcb.MCAttributes.PreserveElements.Value).IsEqualTo(acb.MCAttributes.PreserveElements.Value);
                await Assert.That(clonedAcb.MCAttributes.ProcessContent.Value).IsEqualTo(acb.MCAttributes.ProcessContent.Value);
            }
        }

        /// <summary>
        /// A test for the OpenXmlElement constructor with an outerXml as parameter.
        /// </summary>
        [Test]
        public async Task OpenXmlElementConstructorOuterXmlTest()
        {
            // Check bug #484153.
            var outerXmlWithXmlDecl = "<?xml version=\"1.0\" encoding=\"utf-8\"?><customUI  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></customUI>";
            var ex1 = Assert.ThrowsExactly<ArgumentException>(() => new DocumentFormat.OpenXml.Office.CustomUI.CustomUI(outerXmlWithXmlDecl));
            await Assert.That(ex1.Message).StartsWith(ExceptionMessages.InvalidOuterXml);

            // Valid outer xml
            var validOuterXml = "<customUI  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></customUI>";
            var cUi2 = new DocumentFormat.OpenXml.Office.CustomUI.CustomUI(validOuterXml);
            await Assert.That(cUi2.OuterXml).IsEqualTo(validOuterXml);

            // Valid outer xml but starting with whitespace.
            var validOuterXmlWithWhitespaces = "     <customUI  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></customUI>";
            var cUi3 = new DocumentFormat.OpenXml.Office.CustomUI.CustomUI(validOuterXmlWithWhitespaces);

            // The whitespace should be trimmed when getting OuterXml.
            await Assert.That(cUi2.OuterXml).IsEqualTo(validOuterXml);

            // verify bug #671248
            var paragraphXml = "<w:p xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\" " +
                        "xmlns:w14=\"http://schemas.microsoft.com/office/word/2007/5/30/wordml\" " +
                        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" w:rsidR=\"00A35C47\"  />";
            var p = new Paragraph(paragraphXml);
            await Assert.That(p.MCAttributes).IsNotNull();
            await Assert.That(p.ExtendedAttributes.Count()).IsEqualTo(2);
            await Assert.That(p.RsidParagraphAddition).IsNotNull();
        }

        /// <summary>
        /// A test for the OpenXmlElement.ChildElements{get;}.
        /// </summary>
        [Test]
        public async Task ChildElementsTest()
        {
            var p = new Paragraph();
            var pPr = p.AppendChild(new ParagraphProperties());
            var r = p.AppendChild(new Run());
            var rPr = r.AppendChild(new RunProperties());
            var b = rPr.Bold = new Bold();
            var t = r.AppendChild(new Text("Text"));
            var unknown1 = p.AppendChild(new OpenXmlUnknownElement("tmp:node", "http://temp"));
            var unknown2 = unknown1.AppendChild(new OpenXmlUnknownElement("tmp:node2", "http://temp"));
            var miscNode = p.AppendChild(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comment -->"));

            await Assert.That(p.ChildElements.Count).IsEqualTo(4);

            var enumerator = p.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsTrue();
            await Assert.That(enumerator.Current).IsSameReferenceAs(pPr);

            await Assert.That(enumerator.MoveNext()).IsTrue();
            await Assert.That(enumerator.Current).IsSameReferenceAs(r);
            await Assert.That(enumerator.MoveNext()).IsTrue();
            await Assert.That(enumerator.MoveNext()).IsTrue();
            await Assert.That(enumerator.MoveNext()).IsFalse(); // the end

            // pPr, empty children
            await Assert.That(pPr.ChildElements).IsEmpty();
            enumerator = pPr.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsFalse();

            // r, two child
            await Assert.That(r.ChildElements.Count).IsEqualTo(2);
            enumerator = r.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsTrue();
            await Assert.That(enumerator.Current).IsSameReferenceAs(rPr);

            // rPr, one child
            await Assert.That(rPr.ChildElements).HasSingleItem();
            enumerator = rPr.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsTrue();

            // b, leaf element
            await Assert.That(b.ChildElements).IsEmpty();
            enumerator = b.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsFalse();

            // t, leaf text element
            await Assert.That(t.ChildElements).IsEmpty();
            enumerator = t.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsFalse();

            // unknown1, one child
            await Assert.That(unknown1.ChildElements).HasSingleItem();
            enumerator = unknown1.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsTrue();

            // unknown2, empty children
            await Assert.That(unknown2.ChildElements).IsEmpty();
            enumerator = unknown2.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsFalse();

            // miscNode
            await Assert.That(miscNode.ChildElements).IsEmpty();
            enumerator = miscNode.ChildElements.GetEnumerator();
            await Assert.That(enumerator.MoveNext()).IsFalse();
        }

        /// <summary>
        /// test the namespace declaration property
        /// </summary>
        [Test]
        public async Task NSDeclTest()
        {
            var p = new Paragraph();
            p.ParagraphId = "123";

            // NamespaceDeclarations is not null
            await Assert.That(p.NamespaceDeclarations).IsEmpty();

            p.AddNamespaceDeclaration("a", "http://b");
            p.SetAttribute(new OpenXmlAttribute("t", "tt", "http://t", "abcd"));

            await Assert.That(p.LookupPrefix("http://t")).IsNull();
            await Assert.That(p.LookupPrefix("http://schemas.microsoft.com/office/word/2010/wordml\"")).IsNull();

            var xmlcontent = "<w:p xmlns:a=\"http://b\" w14:paraId=\"123\" t:tt=\"abcd\" xmlns:t=\"http://t\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />";
            await Assert.That(p.OuterXml).IsEqualTo(xmlcontent);
            await Assert.That(p.ExtendedAttributes).HasSingleItem();
            await Assert.That(p.NamespaceDeclarations).HasSingleItem();

            p = new Paragraph(xmlcontent);
            await Assert.That(p.ExtendedAttributes).HasSingleItem();
            await Assert.That(p.NamespaceDeclarations.Count()).IsEqualTo(4);

            await Assert.That(p.LookupPrefix("http://b")).IsEqualTo("a");

            await Assert.That(p.LookupPrefix("http://t")).IsEqualTo("t");
            await Assert.That(p.LookupPrefix("http://schemas.microsoft.com/office/word/2010/wordml")).IsEqualTo("w14");

            p.RemoveNamespaceDeclaration("t");
            await Assert.That(p.LookupPrefix("http://t")).IsNull();
        }

        /// <summary>
        /// test the openxmlreader/writer with namespace declaration
        /// </summary>
        [Test]
        public async Task ReaderWithNsTest()
        {
            using (var stream = GetStream(TestFiles.Mcdoc))
            using (var doc = WordprocessingDocument.Open(stream, false))
            using (var reader = OpenXmlPartReader.Create(doc.MainDocumentPart))
            {
                reader.Read();
                await Assert.That(reader.NamespaceDeclarations.Count()).IsEqualTo(15);
                reader.Read();
                await Assert.That(reader.NamespaceDeclarations).IsEmpty();
            }

            var xml = "<document xmlns=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><body/></document>";
            using (var r1 = OpenXmlDomReader.Create(new Document(xml)))
            {
                r1.Read();
                await Assert.That(r1.NamespaceDeclarations).IsEmpty();
            }

            xml = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body a=\"1\"/></w:document>";
            using (var r1 = OpenXmlDomReader.Create(new Document(xml)))
            {
                r1.Read();
                await Assert.That(r1.NamespaceDeclarations).HasSingleItem();
                await Assert.That(r1.Attributes).IsEmpty();
                await Assert.That(r1.HasAttributes).IsFalse();
                r1.Read();
                await Assert.That(r1.NamespaceDeclarations).IsEmpty();
                await Assert.That(r1.Attributes).HasSingleItem();
                await Assert.That(r1.HasAttributes).IsTrue();
            }
        }

        /// <summary>
        /// test the openxmlreader/writer with namespace declaration
        /// </summary>
        [Test]
        public async Task WriterWithNsTest()
        {
            using (var memStream = new MemoryStream())
            {
                using (var target = new OpenXmlPartWriter(memStream))
                {
                    target.WriteStartDocument();
                    target.WriteStartElement(new Document());

                    target.WriteStartElement(new Body(), new List<OpenXmlAttribute>() { new OpenXmlAttribute("a:a", "http://aa", "ab") });

                    target.WriteStartElement(new Paragraph(), null, null);
                    target.WriteEndElement();

                    var ns = new List<KeyValuePair<string, string>>();
                    var item = new KeyValuePair<string, string>("b", "http://aaa");
                    ns.Add(item);
                    target.WriteStartElement(new Table(), null, ns);
                    target.WriteEndElement();

                    target.WriteEndElement();

                    target.WriteEndElement();
                    target.Close();
                }

                memStream.Flush();
                memStream.Seek(0, SeekOrigin.Begin);

                using (var reader = new WordprocessingDocumentPartReader(memStream))
                {
                    // <w:document>
                    reader.Read();
                    await Assert.That(reader.NamespaceDeclarations).HasSingleItem();

                    // <w:body>
                    reader.Read();
                    await Assert.That(reader.NamespaceDeclarations).HasSingleItem();

                    // <w:p>
                    reader.ReadFirstChild();
                    await Assert.That(reader.ElementType.Name).EndsWith("Paragraph");
                    await Assert.That(reader.NamespaceDeclarations).IsEmpty();

                    // <w:p>
                    reader.ReadNextSibling();
                    await Assert.That(reader.ElementType.Name).EndsWith("Table");
                    await Assert.That(reader.NamespaceDeclarations).HasSingleItem();
                }
            }
        }

        /// <summary>
        /// test the clone method
        /// </summary>
        [Test]
        public async Task CloneTest()
        {
            var xml = "<document xmlns=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><body a:b=\"2\" xmlns:a=\"http://a\"/></document>";
            var node = new Document(xml);
            var nod1 = node.Clone() as Document;

            await Assert.That(nod1.ExtendedAttributes.Count()).IsEqualTo(node.ExtendedAttributes.Count());
            await Assert.That(nod1.OuterXml).IsEqualTo(node.OuterXml);
            await Assert.That(nod1.Body.OuterXml).IsEqualTo(node.Body.OuterXml);
        }

        /// <summary>
        /// Test for OpenXmlLeafElement / OpenXmlLeafTextElement on loading redundant childre.
        /// </summary>
        [Test]
        public async Task LeafAndLeafTextElementLoadTest()
        {
            var runOuterXml = "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:rPr><w:strike /><w:vanish><!-- comments is ok --></w:vanish><w:webHidden><w:invalidChild /></w:webHidden></w:rPr>" +
            "<w:t>Run Text.</w:t><w:t><!-- comments is ok -->Text 2</w:t><w:t>Text 3.<invalidElement /></w:t></w:r>";

            var openxmlElement = new Run(runOuterXml);

            var strike = openxmlElement.RunProperties.Strike;
            await Assert.That(strike.ShadowElement).IsNull();

            var varnish = openxmlElement.RunProperties.Vanish;
            await Assert.That((varnish.ShadowElement.FirstChild as OpenXmlMiscNode).XmlNodeType).IsEqualTo(XmlNodeType.Comment);
            await Assert.That(varnish.InnerXml).IsEqualTo("<!-- comments is ok -->");
            await Assert.That(varnish.OuterXml).IsEqualTo("<w:vanish xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><!-- comments is ok --></w:vanish>");

            var webHidden = openxmlElement.RunProperties.WebHidden;
            await Assert.That((webHidden.ShadowElement.FirstChild as OpenXmlUnknownElement).LocalName).IsEqualTo("invalidChild");
            await Assert.That(webHidden.InnerXml).IsEqualTo("<w:invalidChild xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />");
            await Assert.That(webHidden.OuterXml).IsEqualTo("<w:webHidden xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:invalidChild xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" /></w:webHidden>");

            var t1 = openxmlElement.GetFirstChild<Text>();
            await Assert.That(t1.ShadowElement).IsNull();
            await Assert.That(t1.Text).IsEqualTo("Run Text.");
            await Assert.That(t1.InnerXml).IsEqualTo("Run Text.");
            await Assert.That(t1.OuterXml).IsEqualTo("<w:t xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">Run Text.</w:t>");

            var t2 = t1.NextSibling() as Text;
            await Assert.That((t2.ShadowElement.FirstChild as OpenXmlMiscNode).XmlNodeType).IsEqualTo(XmlNodeType.Comment);
            await Assert.That(t2.Text).IsEqualTo("Text 2");
            await Assert.That(t2.InnerXml).IsEqualTo("<!-- comments is ok -->Text 2");
            await Assert.That(t2.OuterXml).IsEqualTo("<w:t xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><!-- comments is ok -->Text 2</w:t>");

            var t3 = t2.NextSibling() as Text;
            await Assert.That((t3.ShadowElement.FirstChild as OpenXmlMiscNode).XmlNodeType).IsEqualTo(XmlNodeType.Text);
            await Assert.That((t3.ShadowElement.LastChild as OpenXmlUnknownElement).LocalName).IsEqualTo("invalidElement");
            await Assert.That(t3.Text).IsEqualTo("Text 3.");
            await Assert.That(t3.InnerXml).IsEqualTo("Text 3.<invalidElement />");
            await Assert.That(t3.OuterXml).IsEqualTo("<w:t xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">Text 3.<invalidElement /></w:t>");

            // bug #725597
            var run = new Run("<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t xml:space=\"preserve\"><w:rFonts w:hint=\"eastAsia\" /></w:t></w:r>");
            var text = run.FirstChild as Text;
            await Assert.That(text.InnerXml).IsEqualTo("<w:rFonts w:hint=\"eastAsia\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />");
            await Assert.That(text.OuterXml).IsEqualTo("<w:t xml:space=\"preserve\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:rFonts w:hint=\"eastAsia\" /></w:t>");
        }

        /// <summary>
        /// A test for creating O15 elements
        /// </summary>
        [Test]
        public async Task O15ElementTest()
        {
            try
            {
                // Well, if CommentEx is not integrated in the SDK, we can't even compile this unit test project...

                // Check if CommentEx is available.
                var commentEx = new DocumentFormat.OpenXml.Office2013.Word.CommentEx();
                await Assert.That(commentEx).IsNotNull();
            }
            catch
            {
                Assert.Fail("Should not throw exception.");
            }
        }

        [Test]
        public async Task AttributesAvailableWhenInitializedWithOuterXml()
        {
            var style1 = new Style { StyleId = new StringValue("1") };
            var style2 = new Style(style1.OuterXml);

            await Assert.That(style2.StyleId).IsEqualTo(style1.StyleId);
        }

        [Test]
        public async Task AttributesAvailableWhenOuterXmlUpdated()
        {
            var style1 = new Style { StyleId = new StringValue("1") };
            var style2 = new Style { OuterXml = style1.OuterXml };

            await Assert.That(style2.StyleId).IsEqualTo(style1.StyleId);
        }
    }
}
