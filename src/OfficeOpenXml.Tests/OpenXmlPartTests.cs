// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Text;
using DocumentFormat.OpenXml.Spreadsheet;

namespace DocumentFormat.OpenXml.Packaging.Tests;

public class OpenXmlPartTests
{
    [Arguments(FileAccess.Write)]
    [Arguments(FileAccess.ReadWrite)]
    [Test]
    public async Task GetStreamWrite(FileAccess access)
    {
        // Arrange
        const string expected = """<x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:si><x:t>Test</x:t></x:si></x:sst>""";
        var stream = new MemoryStream();
        {
            using var package = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
            var wb = package.AddWorkbookPart();

            var part = wb.AddNewPart<SharedStringTablePart>();

            part.SharedStringTable = new SharedStringTable();

            using var partStream = part.GetStream(FileMode.Create, access);

            var bytes = Encoding.UTF8.GetBytes(expected);
            partStream.Write(bytes, 0, bytes.Length);
        }

        // Reopen package
        stream.Position = 0;
        using var spreadsheet = SpreadsheetDocument.Open(stream, isEditable: false);

        // Assert
        await Assert.That(spreadsheet.WorkbookPart.SharedStringTablePart.RootElement.OuterXml).IsEqualTo(expected);
    }

    [Arguments(FileAccess.Write)]
    [Arguments(FileAccess.ReadWrite)]
    [Test]
    public async Task GetStreamWriteNoUpdates(FileAccess access)
    {
        // Arrange
        const string expected = """<x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" />""";
        var stream = new MemoryStream();
        {
            using var package = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
            var wb = package.AddWorkbookPart();

            var part = wb.AddNewPart<SharedStringTablePart>();

            part.SharedStringTable = new SharedStringTable();

            package.Save();

            using var partStream = part.GetStream(FileMode.Open, access);
        }

        // Reopen package
        stream.Position = 0;
        using var spreadsheet = SpreadsheetDocument.Open(stream, isEditable: false);

        // Assert
        await Assert.That(spreadsheet.WorkbookPart.SharedStringTablePart.RootElement.OuterXml).IsEqualTo(expected);
    }
}
