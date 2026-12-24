// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for OpenXmlPartTest and is intended
    /// to contain all OpenXmlPartTest Unit Tests
    /// </summary>
    public class OpenXmlPartTest
    {
        /// <summary>
        /// A test for RootElement
        /// </summary>
        [Test]
        public async Task RootElementTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                OpenXmlPart target = testDocument.MainDocumentPart;
                OpenXmlPartRootElement actual;
                actual = target.RootElement;
                await Assert.That(actual).IsTypeOf<Document>();
                await Assert.That(actual).IsSameReferenceAs(testDocument.MainDocumentPart.Document);

                target = testDocument.MainDocumentPart.WordprocessingCommentsPart;
                actual = target.RootElement;
                await Assert.That(actual).IsTypeOf<Comments>();
                await Assert.That(actual).IsSameReferenceAs(testDocument.MainDocumentPart.WordprocessingCommentsPart.Comments);

                target = testDocument.MainDocumentPart.ImageParts.First();
                actual = target.RootElement;
                await Assert.That(actual).IsNull();
            }
        }

        [Test]
        public async Task RootElementTest2()
        {
            using (var stream = new MemoryStream())
            using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mainPart = testDocument.AddMainDocumentPart();
                await Assert.That(mainPart.Document).IsNull();

                using (var partStream = mainPart.GetStream(FileMode.OpenOrCreate, FileAccess.Write))
                using (var textWriter = new StreamWriter(partStream))
                {
                    textWriter.WriteLine(" ");
                }

                await Assert.That(mainPart.Document).IsNull();
            }
        }

        /// <summary>
        /// HyperlinkRelationshipTest.
        /// </summary>
        [Test]
        public async Task HyperlinkRelationshipTest()
        {
            using (var stream = GetStream(TestFiles.May_12_04))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator();
                var errors = validator.Validate(testDocument);
                await Assert.That(errors).IsEmpty();

                var mainPart = testDocument.MainDocumentPart;

                await Assert.That(mainPart.ExternalRelationships).IsEmpty();
                await Assert.That(mainPart.HyperlinkRelationships.Count()).IsEqualTo(71);

                var rid15 = mainPart.GetReferenceRelationship("rId15");
                await Assert.That(rid15.Id).IsEqualTo("rId15");
                await Assert.That(rid15.Uri).IsEqualTo(new System.Uri("#_THIS_WEEK_IN", System.UriKind.Relative));
                await Assert.That(rid15.IsExternal).IsFalse();

                var rid18 = mainPart.GetReferenceRelationship("rId18");
                await Assert.That(rid18.Id).IsEqualTo("rId18");
                await Assert.That(rid18.Uri).IsEqualTo(new System.Uri("http://www.iaswresearch.org/"));
                await Assert.That(rid18.IsExternal).IsTrue();
            }
        }

        [Test]
        public async Task HyperlinkRelationshipTest2()
        {
            using (var stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = testDocument.AddMainDocumentPart();
                    var paragraph = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(new Body());
                    mainPart.Document = new Document(new Body(paragraph));
                    mainPart.Document.Save();

                    var newUri = new System.Uri("#New", System.UriKind.Relative);
                    var ridnew = mainPart.AddHyperlinkRelationship(newUri, false);
                    var newRel = mainPart.PackagePart.Relationships[ridnew.Id];
                    await Assert.That(newRel.TargetMode).IsEqualTo(System.IO.Packaging.TargetMode.Internal);
                    await Assert.That(newRel.Id).IsEqualTo(ridnew.Id);
                    await Assert.That(newRel.TargetUri).IsEqualTo(newUri);
                    await Assert.That(newRel.RelationshipType).IsEqualTo(HyperlinkRelationship.RelationshipTypeConst);

                    mainPart.DeleteReferenceRelationship(ridnew);
                    await Assert.That(mainPart.HyperlinkRelationships).IsEmpty();

                    newUri = new System.Uri("http://microsoft.com", System.UriKind.Absolute);
                    ridnew = mainPart.AddHyperlinkRelationship(newUri, true, ridnew.Id);
                    newRel = mainPart.PackagePart.Relationships[ridnew.Id];
                    await Assert.That(newRel.TargetMode).IsEqualTo(System.IO.Packaging.TargetMode.External);
                    await Assert.That(newRel.Id).IsEqualTo(ridnew.Id);
                    await Assert.That(newRel.TargetUri).IsEqualTo(newUri);
                    await Assert.That(newRel.RelationshipType).IsEqualTo(HyperlinkRelationship.RelationshipTypeConst);
                }

                // Test the OpenXmlPartContainer.AddSubPartFromOtherPackage().
                // The method should import all hyperlink relationships.
                stream.Seek(0, SeekOrigin.Begin);
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                using (var sourcestream = GetStream(TestFiles.May_12_04))
                using (var sourceDocument = WordprocessingDocument.Open(sourcestream, false))
                {
                    var parts = new System.Collections.Generic.Dictionary<OpenXmlPart, bool>();
                    sourceDocument.MainDocumentPart.FindAllReachableParts(parts);
                    var partCounts = parts.Count;

                    var hyperlinksBefore = sourceDocument.MainDocumentPart.HyperlinkRelationships.ToArray();
                    var externalRelsBefore = sourceDocument.MainDocumentPart.ExternalRelationships.ToArray();

                    testDocument.AddPart(sourceDocument.MainDocumentPart);
                    parts.Clear();
                    testDocument.MainDocumentPart.FindAllReachableParts(parts);

                    // all parts under the main document part should be imported.
                    await Assert.That(parts.Count).IsEqualTo(partCounts);

                    var hyperlinksAfter = testDocument.MainDocumentPart.HyperlinkRelationships.ToArray();
                    var externalRelsAfter = testDocument.MainDocumentPart.ExternalRelationships.ToArray();

                    // all hyperlink relationships should be imported.
                    await Assert.That(hyperlinksAfter.Length).IsEqualTo(hyperlinksBefore.Length);
                    for (var i = 0; i < hyperlinksBefore.Length; i++)
                    {
                        await Assert.That(hyperlinksAfter[i].Id).IsEqualTo(hyperlinksBefore[i].Id);
                        await Assert.That(hyperlinksAfter[i].IsExternal).IsEqualTo(hyperlinksBefore[i].IsExternal);
                        await Assert.That(hyperlinksAfter[i].Uri).IsEqualTo(hyperlinksBefore[i].Uri);
                    }

                    // all external relationships should be imported.
                    await Assert.That(externalRelsAfter.Length).IsEqualTo(externalRelsBefore.Length);
                }
            }
        }

        [Test]
        public async Task HyperlinkRelationshipTest3()
        {
            using (var stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = testDocument.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    var body = mainPart.Document.AppendChild(new Body());

                    var link = mainPart.AddHyperlinkRelationship(new System.Uri(string.Empty, System.UriKind.RelativeOrAbsolute), true);
                    body.AppendChild(new Paragraph(new Hyperlink(new Run(new Text("empty URI link"))) { Id = link.Id }));

                    var validator = new OpenXmlValidator();
                    var errors = validator.Validate(testDocument);
                    await Assert.That(errors).IsEmpty();
                }

                stream.Seek(0, SeekOrigin.Begin);

                // System.Xml.XmlException occurs while opening
                using (var wordDocument = WordprocessingDocument.Open(stream, true))
                {
                    await Assert.That(wordDocument.MainDocumentPart.HyperlinkRelationships).HasSingleItem();
                }
            }
        }

        /// <summary>
        /// ChangePartIdTest.
        /// </summary>
        [Test]
        public async Task ChangePartIdTest()
        {
            using (Stream stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainDocPart = testDocument.AddMainDocumentPart();
                    var commentsPart = mainDocPart.AddNewPart<WordprocessingCommentsPart>("rId1");
                    var headerPart = mainDocPart.AddNewPart<HeaderPart>("rId2");

                    mainDocPart.ChangeIdOfPart(commentsPart, "rId3");
                    mainDocPart.ChangeIdOfPart(headerPart, "rId1");

                    await Assert.That(mainDocPart.ChildrenRelationshipParts.Count).IsEqualTo(2);
                    await Assert.That(mainDocPart.ChildrenRelationshipParts.Contains("rId2")).IsFalse();
                    await Assert.That(mainDocPart.ChildrenRelationshipParts.Contains("rId3")).IsTrue();

                    var rId = mainDocPart.GetIdOfPart(mainDocPart.WordprocessingCommentsPart);
                    await Assert.That(rId).IsEqualTo("rId3");
                    var rId1Part = mainDocPart.GetPartById("rId1");
                    await Assert.That(rId1Part).IsTypeOf<HeaderPart>();
                    await Assert.That(rId1Part).IsSameReferenceAs(headerPart);
                }

                stream.Flush();

                using (var loadedDoc = WordprocessingDocument.Open(stream, false))
                {
                    var mainDocPart = loadedDoc.MainDocumentPart;
                    await Assert.That(mainDocPart.ChildrenRelationshipParts.Count).IsEqualTo(2);

                    var rId = mainDocPart.GetIdOfPart(mainDocPart.WordprocessingCommentsPart);
                    await Assert.That(rId).IsEqualTo("rId3");
                    var headerPart = mainDocPart.GetPartById("rId1");
                    await Assert.That(headerPart).IsTypeOf<HeaderPart>();
                    await Assert.That(headerPart).IsSameReferenceAs(mainDocPart.HeaderParts.First());
                }
            }
        }

        /// <summary>
        /// AddPartTest.
        /// </summary>
        [Test]
        public async Task AddPartTest()
        {
            using (var stream = new MemoryStream())
            {
                using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    doc.AddMainDocumentPart();
                    var document = doc.MainDocumentPart.Document = new Document();
                    document.Save();
                    var imagePart = doc.MainDocumentPart.AddImagePart(ImagePartType.Jpeg);
                    var extendedSubPart = doc.MainDocumentPart.AddExtendedPart("http://temp", "text/xml", ".xml", "tempId");

                    var extendedPart = doc.AddExtendedPart("http://temp", "text/xml", ".xml", "tempId");

                    // can add parts
                    OpenXmlPart subPart = extendedPart.AddPart(doc.MainDocumentPart);
                    await Assert.That(doc.MainDocumentPart).IsSameReferenceAs(subPart);

                    var rId = extendedPart.CreateRelationshipToPart(imagePart);
                    await Assert.That(extendedPart.GetPartById(rId)).IsSameReferenceAs(imagePart);

                    // can add ExtendedPart.
                    subPart = extendedPart.AddPart(extendedSubPart);
                    await Assert.That(subPart).IsSameReferenceAs(extendedSubPart);

                    // Can create new strong typed part under ExtendedPart.
                    subPart = extendedPart.AddNewPart<CustomXmlPart>("application/xml", "data1");
                    await Assert.That(extendedPart.GetSubPartOfType<CustomXmlPart>()).IsSameReferenceAs(subPart);

                    subPart = extendedPart.AddExtendedPart("http://temp", "text/xml", ".xml", "tempId2");
                    await Assert.That(extendedPart.GetPartById("tempId2")).IsSameReferenceAs(subPart);

                    extendedPart.DeletePart(subPart);

                    extendedPart.DeletePart(extendedPart.GetSubPartOfType<ImagePart>());
                    await Assert.That(extendedPart.GetSubPartOfType<ImagePart>()).IsNull();

                    extendedPart.DeleteParts(extendedPart.GetPartsOfType<ImagePart>().ToArray());
                    await Assert.That(extendedPart.GetSubPartOfType<ImagePart>()).IsNull();
                }
            }
        }

        [Test]
        public async Task DeleteInvalidPartIdSafely()
        {
            using (Stream stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var testId = "invalidId";
                    var mainDocPart = testDocument.AddMainDocumentPart();
                    await Assert.That(mainDocPart.TryGetPartById(testId, out _)).IsFalse();
                    await Assert.That(mainDocPart.DeletePart(testId)).IsFalse();
                }
            }
        }

        [Test]
        public async Task UnloadRootElementTest()
        {
            using (Stream stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = testDocument.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    mainPart.Document.AppendChild(new Body());

                    var rootElement = mainPart.RootElement;
                    await Assert.That(rootElement).IsNotNull();

                    var unloadedRootElement = mainPart.UnloadRootElement();
                    var newRootElement = mainPart.RootElement;
                    await Assert.That(newRootElement).IsNull();
                    await Assert.That(unloadedRootElement).IsNotNull();
                    await Assert.That(unloadedRootElement).IsSameReferenceAs(rootElement);
                }
            }
        }

        [Test]
        public async Task SavingPartDoesNotUnloadRoot()
        {
            // Arrange
            using Stream stream = new MemoryStream();
            using var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

            var mainPart = testDocument.AddMainDocumentPart();
            mainPart.Document = new Document();
            mainPart.Document.AppendChild(new Body());

            var rootElement = mainPart.RootElement;
            await Assert.That(rootElement).IsNotNull();

            // Act
            mainPart.RootElement.Save();

            // Assert
            await Assert.That(mainPart.RootElement).IsSameReferenceAs(rootElement);
        }
    }
}
