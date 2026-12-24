// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Tests
{
    public abstract class ConformanceTestBase
<TGeneratedCode, TPackage, TElement>         where TElement : OpenXmlElement
        where TPackage : OpenXmlPackage
        where TGeneratedCode : IGeneratedDocument, new()
    {
        protected delegate Task ElementHandler(TElement element);

        protected async Task SimpleReadWriteTest(ElementHandler preTest, Action<TElement> update, ElementHandler postTest)
        {
            using (var stream = new MemoryStream())
            {
                var generator = new TGeneratedCode();
                generator.CreatePackage(stream);

                using (var package = OpenDocument(stream, true))
                {
                    var elements = await GetElements(package);

                    await preTest(elements.First());
                    update(elements.First());
                }

                using (var package = OpenDocument(stream, false))
                {
                    var elements = await GetElements(package);

                    await postTest(elements.First());
                }
            }
        }

        /// <summary>
        /// Opens an existing document
        /// </summary>
        /// <param name="path">file path to open</param>
        /// <param name="enableEdit">open the file in writable mode</param>
        /// <returns>document package</returns>
        protected OpenXmlPackage OpenDocument(Stream stream, bool enableEdit)
        {
            var settings = new OpenSettings()
            {
                MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(
                        MarkupCompatibilityProcessMode.ProcessAllParts,
                        DocumentFormat.OpenXml.FileFormatVersions.Office2013),
            };

            if (typeof(TPackage) == typeof(WordprocessingDocument))
            {
                return WordprocessingDocument.Open(stream, enableEdit, settings);
            }
            else if (typeof(TPackage) == typeof(PresentationDocument))
            {
                return PresentationDocument.Open(stream, enableEdit, settings);
            }
            else if (typeof(TPackage) == typeof(SpreadsheetDocument))
            {
                return SpreadsheetDocument.Open(stream, enableEdit, settings);
            }

            throw new ArgumentOutOfRangeException(nameof(TPackage));
        }

        /// <summary>
        /// Obtains elements in a document package
        /// </summary>
        /// <typeparam name="TElement">Element type</typeparam>
        /// <param name="package">Target document</param>
        /// <returns>Found elements</returns>
        protected async Task<IEnumerable<TElement>> GetElements(OpenXmlPackage package)
        {
            var elements = new List<TElement>();

            var wordprocessing = package as WordprocessingDocument;
            var presentation = package as PresentationDocument;
            var spreadsheet = package as SpreadsheetDocument;

            if (wordprocessing is not null)
            {
                elements.AddRange(wordprocessing.MainDocumentPart.Document.Descendants<TElement>());
            }
            else if (presentation is not null)
            {
                foreach (var slidePart in presentation.PresentationPart.SlideParts)
                {
                    elements.AddRange(slidePart.Slide.Descendants<TElement>());
                }
            }
            else if (spreadsheet is not null)
            {
                foreach (var sheet in spreadsheet.WorkbookPart.Workbook.Sheets)
                {
                    elements.AddRange(sheet.Descendants<TElement>());
                }
            }

            await Assert.That(elements.Count > 0).IsTrue().Because(string.Format(
                    "Elements [{0}] are detected in [{1}]",
                    typeof(TElement).ToString(),
                    package.Package.PackageProperties.Title));

            return elements;
        }
    }
}
