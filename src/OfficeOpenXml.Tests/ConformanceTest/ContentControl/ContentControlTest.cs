// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Tests.ContentControlClass;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests.ContentControl
{
    public class ContentControlTest
    {
        [Test]
        public async Task ContentControl01EditElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                EditElement.EditContentControlElements(stream);
                await VerifyElement.VerifyContentControlElement(stream);
            }
        }

        [Test]
        public async Task ContentControl03DeleteElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                using (var package = WordprocessingDocument.Open(stream, true))
                {
                    foreach (var sdtElement in package.MainDocumentPart.Document.Descendants<SdtElement>().Reverse())
                    {
                        sdtElement.Remove();
                    }
                }

                using (var package = WordprocessingDocument.Open(stream, false))
                {
                    await Assert.That(package.MainDocumentPart.Document.Descendants<SdtElement>()).IsEmpty();
                }
            }
        }
    }
}
