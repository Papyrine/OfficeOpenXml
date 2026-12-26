// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests;

public class CreateFromTemplateTests
{
    // The template was never closed. That only left a temporary copy of it behind while every document that
    // was read had one. Now the template is read from its file, which would stay open.
    [Test]
    public async Task TheTemplateIsClosedOnceItIsCopied()
    {
        using var word = OpenFile(TestFiles.Templates.Document, FileAccess.ReadWrite);
        using var spreadsheet = OpenFile(TestFiles.Templates.Spreadsheet, FileAccess.ReadWrite);
        using var presentation = OpenFile(TestFiles.Templates.Presentation, FileAccess.ReadWrite);

        using var document = WordprocessingDocument.CreateFromTemplate(word.Path);
        using var workbook = SpreadsheetDocument.CreateFromTemplate(spreadsheet.Path);
        using var slides = PresentationDocument.CreateFromTemplate(presentation.Path);

        IFile[] templates = [word, spreadsheet, presentation];

        foreach (var template in templates)
        {
            // Fails while anything has the file open
            using (File.Open(template.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
            }
        }

        // The documents don't need their templates any more
        await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
        await Assert.That(workbook.WorkbookPart!.Workbook!.Sheets).IsNotNull();
        await Assert.That(slides.PresentationPart!.Presentation!.SlideIdList).IsNotNull();
        await Assert.That(PartLengths(document)).IsGreaterThan(0);
        await Assert.That(PartLengths(workbook)).IsGreaterThan(0);
        await Assert.That(PartLengths(slides)).IsGreaterThan(0);
    }

    static long PartLengths(OpenXmlPackage package)
    {
        long length = 0;

        foreach (var part in package.GetAllParts())
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            length += copy.Length;
        }

        return length;
    }

    [Test]
    public void CanCreatePresentationFromTemplate()
    {
        using (var stream = OpenFile(TestFiles.Templates.Presentation, FileAccess.ReadWrite))
        using (var packageDocument = PresentationDocument.CreateFromTemplate(stream.Path))
        {
            var part = packageDocument.PresentationPart;
            var root = part!.Presentation;

            _ = packageDocument.Clone(Path.GetTempFileName());
        }
    }

    [Test]
    public void CanCreateSpreadsheetFromTemplate()
    {
        using (var stream = OpenFile(TestFiles.Templates.Spreadsheet, FileAccess.ReadWrite))
        using (var packageDocument = SpreadsheetDocument.CreateFromTemplate(stream.Path))
        {
            var part = packageDocument.WorkbookPart;
            var root = part!.Workbook;

            _ = packageDocument.Clone(Path.GetTempFileName());
        }
    }

    [Test]
    public void CanCreateWordprocessingDocumentFromTemplate()
    {
        using (var stream = OpenFile(TestFiles.Templates.Document, FileAccess.ReadWrite))
        using (var packageDocument = WordprocessingDocument.CreateFromTemplate(stream.Path))
        {
            var part = packageDocument.MainDocumentPart;
            var root = part!.Document;

            _ = packageDocument.Clone(Path.GetTempFileName());
        }
    }
}
