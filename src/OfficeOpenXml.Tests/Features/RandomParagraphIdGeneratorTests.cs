// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Features
{
    public class RandomParagraphIdGeneratorTests
    {
        static async Task<int> CreateTestDocument(Stream stream, int count)
        {
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
            wordDocument.AddParagraphIdFeature();

            var paraIdCollection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            var part = wordDocument.AddMainDocumentPart();
            var body = new Body();
            part.Document = new Document(body);

            for (var i = 0; i < count; i++)
            {
                Paragraph paragraph = new();

                body.AppendChild(paragraph);
                paragraph.AppendChild(new Run(new Text(paragraph.ParagraphId!.Value!)));
            }

            await Assert.That(paraIdCollection.Count).IsEqualTo(count);

            return count;
        }

        static async Task<int> UpdateTestDocument(Stream stream, int start, int end)
        {
            using var wordDocument = WordprocessingDocument.Open(stream, true);
            wordDocument.AddParagraphIdFeature();

            var paraIdCollection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            var part = wordDocument.MainDocumentPart!;
            var body = part.Document!.Body!;

            // The MainDocumentPart's DOM tree must have been loaded by accessing
            // the Document property before determining the number of w14:paraId
            // values currently existing in the scope of the WordprocessingDocument.
            await Assert.That(paraIdCollection.Count).IsEqualTo(start);

            for (var i = start; i < end; i++)
            {
                var paragraph = body.AppendChild(new Paragraph());
                paragraph.AppendChild(new Run(new Text(paragraph.ParagraphId!.Value!)));
            }

            await Assert.That(paraIdCollection.Count).IsEqualTo(end);

            return end - start;
        }

        static int AddOtherParts(Stream stream, int count)
        {
            const int firstId = 0;

            using var wordDocument = WordprocessingDocument.Open(stream, true);
            wordDocument.AddParagraphIdFeature();

            var mainDocumentPart = wordDocument.MainDocumentPart!;

            // Add Header.
            var headerParagraph = new Paragraph(new Run(new Text("Header")));

            var headerPart = mainDocumentPart.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(headerParagraph);

            // Add Footer.
            var footerParagraph = new Paragraph(new Run(new Text("Footer")));

            var footerPart = mainDocumentPart.AddNewPart<FooterPart>();
            footerPart.Footer = new Footer(footerParagraph);

            // Add Comments.
            var comments = new Comments();

            for (var id = firstId; id < firstId + count; id++)
            {
                var paragraph = new Paragraph(new Run(new Text($"Comment #{id}")));

                comments.AppendChild(new Comment(paragraph)
                {
                    Id = id.ToString(),
                    Author = $"Author #{id}",
                });
            }

            var commentsPart = mainDocumentPart.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = comments;

            // Add Footnotes
            var footnotes = new Footnotes();

            for (var id = firstId; id < firstId + count; id++)
            {
                var paragraph = new Paragraph(new Run(new Text($"Footnote #{id}")));

                footnotes.AppendChild(new Footnote(paragraph)
                {
                    Id = id
                });
            }

            var footnotesPart = mainDocumentPart.AddNewPart<FootnotesPart>();
            footnotesPart.Footnotes = footnotes;

            // Add Endnotes.
            var endnotes = new Endnotes();

            for (var id = firstId; id < firstId + count; id++)
            {
                var paragraph = new Paragraph(new Run(new Text($"Endnote #{id}")));

                endnotes.AppendChild(new Endnote(paragraph)
                {
                    Id = id
                });
            }

            var endnotesPart = mainDocumentPart.AddNewPart<EndnotesPart>();
            endnotesPart.Endnotes = endnotes;

            return (3 * count) + 2;
        }

        [Test]
        public async Task AssignUniqueParagraphIds_WordDocumentWithNonUniqueIds_AllParaIdsUnique()
        {
            // Arrange.
            // Construct a document with 100 different w14:paraId values and many duplicates.
            const int count = 1000;
            const int divisor = 100;
            var body = new Body();

            for (var i = 0; i < count; i++)
            {
                var paragraphId = Convert.ToHexString([0x00, 0x00, 0x00, (byte)(i % divisor)]);
                body.AppendChild(new Paragraph(new Run(new Text(paragraphId)))
                {
                    ParagraphId = paragraphId
                });
            }

            using var stream = new MemoryStream();
            using var wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
            wordDocument.AddParagraphIdFeature();
            var paraIdCollection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            var part = wordDocument.AddMainDocumentPart();
            part.Document = new Document(body);

            // Assert.
            // We have as many registered w14:paraId values as we have w:p elements.
            await Assert.That(paraIdCollection.Count).IsEqualTo(count);

            // When checked independently, the number of w14:paraId values matches.
            var newParaIds = new HashSet<string>(body.Elements<Paragraph>().Select(p => p.ParagraphId!.Value!));
            await Assert.That(newParaIds.Count).IsEqualTo(count);

            // The first 100 w:p elements did not have their w14:paraId value changed.
            foreach (var item in body.Elements<Paragraph>().Take(divisor))
            {
                await Assert.That(item.ParagraphId!.InnerText).IsEqualTo(item.InnerText);
            }

            // The following 900 w:p elements did have their w14:paraId values changed.
            foreach (var item in body.Elements<Paragraph>().Skip(divisor))
            {
                await Assert.That(item.ParagraphId!.InnerText).IsNotEqualTo(item.InnerText);
            }
        }

        [Test]
        public async Task Constructor_WordprocessingDocument_ExistingParaIds_ParaIdsRegistered()
        {
            // Arrange, creating a new WordprocessingDocument.
            const int count = 100;
            using var stream = new MemoryStream();
            var total = await CreateTestDocument(stream, count);
            total += AddOtherParts(stream, count);

            using var wordDocument = WordprocessingDocument.Open(stream, true);
            wordDocument.AddParagraphIdFeature();
            var collection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            // Assert that we have the expected number of registered w14:paraId values.
            await Assert.That(collection.Count).IsEqualTo(total);
        }

        [Test]
        public async Task CreateUniqueParagraphId_IterativelyUpdatedWordDocument_AllParaIdsUnique()
        {
            const int iterations = 3;
            const int count = 10000;

            // Create new document in first iteration.
            using var stream = new MemoryStream();
            var total = await CreateTestDocument(stream, count);

            for (var i = 1; i < iterations; i++)
            {
                // Update document in second and following iterations.
                total += await UpdateTestDocument(stream, i * count, (i + 1) * count);
            }

            // Assert that we have the expected total number of w14:paraId values
            // and no duplicates.
            using var wordDocument = WordprocessingDocument.Open(stream, true);
            wordDocument.AddParagraphIdFeature();
            var paraIdCollection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            var body = wordDocument.MainDocumentPart!.Document!.Body!;

            await Assert.That(body.Elements<Paragraph>().Count()).IsEqualTo(total);
            await Assert.That(paraIdCollection.Count).IsEqualTo(total);
        }

        [Test]
        public async Task RegisterAllParagraphIds_WordDocumentWithMultipleParts_AllParagraphIdsRegistered()
        {
            // Arrange, creating a new WordprocessingDocument.
            const int count = 100;
            using var stream = new MemoryStream();
            var total = await CreateTestDocument(stream, count);
            total += AddOtherParts(stream, count);

            using var wordDocument = WordprocessingDocument.Open(stream, true);
            wordDocument.AddParagraphIdFeature();
            var paraIdCollection = wordDocument.Features.GetRequired<IParagraphIdCollectionFeature>();

            // Assert that all w14:paraId values have been registered.
            await Assert.That(paraIdCollection.Count).IsEqualTo(total);
        }
    }
}
