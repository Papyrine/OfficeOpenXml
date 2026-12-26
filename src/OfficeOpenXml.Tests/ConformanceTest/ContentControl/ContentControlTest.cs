// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.ContentControl;

public class ContentControlTest
{
    [Test]
    public async Task ContentControl01EditElement()
    {
        using var stream = GetStream(Generated.ContentControl, true);

        EditElement.EditContentControlElements(stream);
        await VerifyElement.VerifyContentControlElement(stream);
    }

    [Test]
    public async Task ContentControl03DeleteElement()
    {
        using var stream = GetStream(Generated.ContentControl, true);

        using (var package = WordprocessingDocument.Open(stream, true))
        {
            foreach (var sdtElement in package.MainDocumentPart!.Document!.Descendants<SdtElement>().Reverse())
            {
                sdtElement.Remove();
            }
        }

        using (var package = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(package.MainDocumentPart!.Document!.Descendants<SdtElement>()).IsEmpty();
        }
    }
}
