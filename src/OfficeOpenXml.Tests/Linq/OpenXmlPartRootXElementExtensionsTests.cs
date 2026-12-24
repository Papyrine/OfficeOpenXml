// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Linq.Tests
{
    public class OpenXmlPartRootXElementExtensionsTests
    {
        private const string HelloWorld = "Hello World!";

        private static readonly XAttribute XmlnsW = new(XNamespace.Xmlns + "w", W.w);

        private static XElement HelloWorldXElement =>
            new(W.document, XmlnsW,
                new XElement(W.body,
                    new XElement(W.p,
                        new XElement(W.r,
                            new XElement(W.t, "Hello World!")))));

        private static XDocument HelloWorldXDocument =>
            new(new XDeclaration("1.0", "UTF-8", "yes"), HelloWorldXElement);

        private static Document HelloWordDocument =>
            new(new Body(new Paragraph(new Run(new Text(HelloWorld)))));

        private static readonly string HelloWorldXmlString =
            HelloWorldXElement.ToString(SaveOptions.DisableFormatting);

        [Test]
        public async Task GetXDocument_NewPartWithoutRootElement_XDocumentIsNotNullAndRootIsNull()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            // Act.
            var partXDocument = part.GetXDocument();

            // Assert.
            await Assert.That(partXDocument).IsNotNull();
            await Assert.That(partXDocument.Root).IsNull();
            await Assert.That(part.IsRootXElementLoaded()).IsFalse();
        }

        [Test]
        public async Task GetXDocument_PartWithUnsavedRootElement_XDocumentIsNotNullAndRootXmlStringsAreIdentical()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.Document = HelloWordDocument;

            // Act.
            var partXDocument = part.GetXDocument();

            // Assert.
            await Assert.That(partXDocument).IsNotNull();
            await Assert.That(partXDocument.Root).IsNotNull();
            await Assert.That(partXDocument.Root!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(part.Document.OuterXml);
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();
        }

        [Test]
        public async Task GetXDocument_AfterCallingGetXDocumentAndSetXElement_XDocumentReferencesAreIdentical()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            var expectedPartXDocument = part.GetXDocument();

            var expectedRootXElement = HelloWorldXElement;
            part.SetXElement(expectedRootXElement);

            // Act.
            var partXDocument = part.GetXDocument();

            // Assert.
            await Assert.That(partXDocument).IsSameReferenceAs(expectedPartXDocument);
            await Assert.That(partXDocument.Root).IsSameReferenceAs(expectedRootXElement);
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();
        }

        [Test]
        public async Task GetXElement_NewPartWithoutRootElement_XElementIsNull()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            // Act.
            var rootXElement = part.GetXElement();

            // Assert.
            await Assert.That(rootXElement).IsNull();
            await Assert.That(part.RootElement).IsNull();
            await Assert.That(part.Document).IsNull();

            await Assert.That(part.IsRootXElementLoaded()).IsFalse();
        }

        [Test]
        public async Task GetXElement_PartWithUnsavedRootElement_XElementIsNotNullAndRootXmlStringsAreIdentical()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.Document = HelloWordDocument;

            // Act.
            var rootXElement = part.GetXElement();

            // Assert.
            await Assert.That(rootXElement).IsNotNull();
            await Assert.That(rootXElement!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(part.Document.OuterXml);
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();
        }

        [Test]
        public async Task GetXElement_AfterCallingSetXDocument_XDocumentRootReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.SetXDocument(HelloWorldXDocument);

            // Act and Assert.
            await Assert.That(part.GetXElement()).IsSameReferenceAs(part.GetXDocument().Root);
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();
        }

        [Test]
        public async Task GetXElement_AfterCallingSetXDocumentAndSetXElement_XDocumentRootReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.SetXDocument(HelloWorldXDocument);

            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            var expectedRootXElement = new XElement(W.document, XmlnsW, new XElement(W.body));
            part.SetXElement(expectedRootXElement);

            // Act and Assert.
            await Assert.That(part.GetXElement()).IsSameReferenceAs(part.GetXDocument().Root);
            await Assert.That(part.GetXElement()).IsSameReferenceAs(expectedRootXElement);
        }

        [Test]
        public async Task GetXElement_AfterAddingXElementToXDocument_XDocumentRootReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            var partXDocument = part.GetXDocument();

            await Assert.That(part.IsRootXElementLoaded()).IsFalse();

            var expectedRootXElement = HelloWorldXElement;
            partXDocument.Add(expectedRootXElement);

            // Act and Assert.
            await Assert.That(part.GetXElement()).IsSameReferenceAs(part.GetXDocument().Root);
            await Assert.That(part.GetXElement()).IsSameReferenceAs(expectedRootXElement);
        }

        [Test]
        public async Task GetXElement_AfterReplacingXDocumentsRoot_XDocumentRootReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            var partXDocument = HelloWorldXDocument;
            part.SetXDocument(partXDocument);

            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            var expectedRootXElement = new XElement(W.document, XmlnsW, new XElement(W.body));
            partXDocument.Root!.ReplaceWith(expectedRootXElement);

            // Act and Assert.
            await Assert.That(part.GetXElement()).IsSameReferenceAs(part.GetXDocument().Root);
            await Assert.That(part.GetXElement()).IsSameReferenceAs(expectedRootXElement);
        }

        [Test]
        public async Task SetXDocument_NewPartWithoutRootElement_RootXmlStringsAreIdentical()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            // Act.
            part.SetXDocument(HelloWorldXDocument);

            // Assert.
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            // Note that the RootXElement has the expected markup.
            var partXDocument = part.GetXDocument();
            var rootXElement = partXDocument.Root;

            await Assert.That(rootXElement).IsNotNull();
            await Assert.That(rootXElement!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(HelloWorldXmlString);

            // Note that the RootElement has the expected markup.
            var rootElement = part.RootElement;
            await Assert.That(rootElement).IsNotNull();
            await Assert.That(rootElement!.OuterXml).IsEqualTo(HelloWorldXmlString);

            // Note that the Document has the expected markup.
            var document = part.Document!;
            await Assert.That(document).IsNotNull();
            await Assert.That(document.OuterXml).IsEqualTo(HelloWorldXmlString);
        }

        [Test]
        public async Task SetXDocument_RootIsNull_ArgumentExceptionThrown()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            var partXDocument = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"));
            await Assert.That(partXDocument.Root).IsNull();

            // Act.
            Assert.ThrowsExactly<ArgumentException>(() => part.SetXDocument(partXDocument));
        }

        [Test]
        public async Task SetXElement_NewPartWithoutRootElement_RootXmlStringsAreIdentical()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            // Act.
            part.SetXElement(HelloWorldXElement);

            // Assert.
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            // Note that the RootXElement has the expected markup.
            var rootXElement = part.GetXElement();
            await Assert.That(rootXElement).IsNotNull();
            await Assert.That(rootXElement!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(HelloWorldXmlString);

            // Note that the RootElement has the expected markup.
            var rootElement = part.RootElement;
            await Assert.That(rootElement).IsNotNull();
            await Assert.That(rootElement!.OuterXml).IsEqualTo(HelloWorldXmlString);

            // Note that the Document has the expected markup.
            var document = part.Document!;
            await Assert.That(document).IsNotNull();
            await Assert.That(document.OuterXml).IsEqualTo(HelloWorldXmlString);
        }

        [Test]
        public void SetXElement_Null_ArgumentNullExceptionThrown()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();

            // Act.
            Assert.ThrowsExactly<ArgumentNullException>(() => part.SetXElement(null!));
        }

        [Test]
        public async Task Save_PartXDocumentIsNull_NotSaved()
        {
            // Arrange.
            using var stream = new MemoryStream();

            using (var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var part = wordDocument.AddMainDocumentPart();
                part.Document = HelloWordDocument;
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                await Assert.That(part.GetXDocument()).IsNotNull();
                await Assert.That(part.GetXElement()).IsNotNull();
                await Assert.That(part.IsRootXElementLoaded()).IsTrue();
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                await Assert.That(part.IsRootXElementLoaded()).IsFalse();

                // Act and Assert.
                await Assert.That(part.SaveXDocument()).IsFalse();
                await Assert.That(part.SaveXElement()).IsFalse();
            }
        }

        [Test]
        public async Task Save_PartXDocumentIsNotNullButRootIsNull_NotSaved()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            var partXDocument = part.GetXDocument();

            await Assert.That(partXDocument).IsNotNull();
            await Assert.That(partXDocument.Root).IsNull();
            await Assert.That(part.IsRootXElementLoaded()).IsFalse();

            // Act and Assert.
            await Assert.That(part.SaveXDocument()).IsFalse();
            await Assert.That(part.SaveXElement()).IsFalse();
        }

        [Test]
        public async Task SaveXDocument_PartRootXElementIsNotNull_Saved()
        {
            // Arrange.
            using var stream = new MemoryStream();

            using (var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var part = wordDocument.AddMainDocumentPart();
                part.Document = HelloWordDocument;
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                await Assert.That(part.GetXElement()).IsNotNull();
                await Assert.That(part.IsRootXElementLoaded()).IsTrue();

                // Act and Assert.
                await Assert.That(part.SaveXDocument()).IsTrue();
            }
        }

        [Test]
        public async Task SaveXElement_PartRootXElementIsNotNull_Saved()
        {
            // Arrange.
            using var stream = new MemoryStream();

            using (var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var part = wordDocument.AddMainDocumentPart();
                part.Document = HelloWordDocument;
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                await Assert.That(part.GetXElement()).IsNotNull();
                await Assert.That(part.IsRootXElementLoaded()).IsTrue();

                // Act and Assert.
                await Assert.That(part.SaveXElement()).IsTrue();
            }
        }

        [Test]
        public async Task SaveXElement_AfterSettingRootElementCallingGetXElementAndChangingXElement_RootElementSynchronized()
        {
            // Arrange.
            // Set up a WordprocessingDocument with a MainDocumentPart and a Document with a single paragraph.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.Document = HelloWordDocument;

            // Note that the RootXElement is synchronized with the Document (RootElement).
            await Assert.That(part.GetXElement()!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(HelloWorldXmlString);
            await Assert.That(part.RootElement).IsSameReferenceAs(part.Document);

            // Get the root XElement.
            var root = part.GetXElement();

            await Assert.That(root).IsNotNull();
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            // Add a second paragraph to the RootXElement.
            var body = root!.Elements(W.body).Single();
            body.Add(new XElement(W.p, new XElement(W.r, new XElement(W.t, "Lorem ipsum"))));

            // Note that the Document still has a single paragraph.
            await Assert.That(part.Document.Descendants<Paragraph>()).HasSingleItem();
            await Assert.That(part.RootElement!.Descendants<Paragraph>()).HasSingleItem();

            // Act.
            var saved = part.SaveXElement();

            // Assert.
            // Note that, after saving the RootXElement, the Document has now two paragraphs.
            await Assert.That(saved).IsTrue();
            await Assert.That(part.Document.Descendants<Paragraph>().Count()).IsEqualTo(2);
        }

        [Test]
        public async Task IsRootXElementLoaded_AfterGettingXDocumentFromEmptyPart_FalseReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            await Assert.That(part.GetXDocument().Root).IsNull();

            // Act and Assert.
            await Assert.That(part.IsRootXElementLoaded()).IsFalse();
        }

        [Test]
        public async Task IsRootXElementLoaded_BeforeAndAfterGettingXDocument_FalseAndTrueReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();

            using (var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var part = wordDocument.AddMainDocumentPart();
                part.Document = HelloWordDocument;
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                // Act and Assert that it is not loaded before calling GetXElement().
                await Assert.That(part.IsRootXElementLoaded()).IsFalse();

                // Load the XDocument.
                await Assert.That(part.GetXDocument().Root).IsNotNull();

                // Act and Assert that it is loaded after calling GetXElement().
                await Assert.That(part.IsRootXElementLoaded()).IsTrue();
            }
        }

        [Test]
        public async Task IsRootXElementLoaded_BeforeAndAfterGettingXElement_FalseAndTrueReturned()
        {
            // Arrange.
            using var stream = new MemoryStream();

            using (var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var part = wordDocument.AddMainDocumentPart();
                part.Document = HelloWordDocument;
            }

            using (var wordDocument = WordprocessingDocument.Open(stream, true))
            {
                var part = wordDocument.MainDocumentPart!;

                // Act and Assert that it is not loaded before calling GetXElement().
                await Assert.That(part.IsRootXElementLoaded()).IsFalse();

                // Load the root XElement.
                await Assert.That(part.GetXElement()).IsNotNull();

                // Act and Assert that it is loaded after calling GetXElement().
                await Assert.That(part.IsRootXElementLoaded()).IsTrue();
            }
        }

        [Test]
        public async Task UseCase_NewAndChangedPart_Success()
        {
            // Arrange.
            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var part = wordDocument.AddMainDocumentPart();
            part.Document = HelloWordDocument;
            part.Document.Save();

            await Assert.That(part.RootElement).IsSameReferenceAs(part.Document);
            await Assert.That(part.Document.OuterXml).IsEqualTo(HelloWorldXmlString);
            await Assert.That(part.GetXElement()!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(HelloWorldXmlString);

            // Act and Assert.
            // Add a second W.p
            part.GetXElement()!.Element(W.body)!.Add(new XElement(W.p));

            await Assert.That(part.Document.Descendants<Paragraph>()).HasSingleItem();
            await Assert.That(part.GetXElement()!.Descendants(W.p).Count()).IsEqualTo(2);
            await Assert.That(part.IsRootXElementLoaded()).IsTrue();

            // Reload the Document (RootElement) and note that the RootXElement was reset.
            part.Document.Reload();

            await Assert.That(part.Document.Descendants<Paragraph>()).HasSingleItem();
            await Assert.That(part.GetXElement()!.Descendants(W.p)).HasSingleItem();

            // Re-add a second W.p and save the RootXElement.
            part.GetXElement()!.Element(W.body)!.Add(new XElement(W.p));
            part.SaveXElement();

            await Assert.That(part.Document.Descendants<Paragraph>().Count()).IsEqualTo(2);
            await Assert.That(part.GetXElement()!.Descendants(W.p).Count()).IsEqualTo(2);

            // Add a third Paragraph and save the Document.
            part.Document.Body!.AppendChild(new Paragraph(new Run(new Text("Far far away"))));
            part.Document.Save();

            await Assert.That(part.Document.Descendants<Paragraph>().Count()).IsEqualTo(3);
            await Assert.That(part.GetXElement()!.Descendants(W.p).Count()).IsEqualTo(3);

            // Set a new Document (RootElement).
            part.Document = HelloWordDocument;

            await Assert.That(part.Document.OuterXml).IsEqualTo(HelloWorldXmlString);
            await Assert.That(part.GetXElement()!.ToString(SaveOptions.DisableFormatting)).IsEqualTo(HelloWorldXmlString);
        }
    }
}
