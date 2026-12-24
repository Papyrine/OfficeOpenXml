// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Office2021.Excel.NamedSheetViews;
using OfficeOpenXml.Packaging;

namespace Samples;

/// <summary>
/// Adds a named sheet view to the first worksheet of a workbook. Only Excel on the web shows them.
/// </summary>
public static class NamedSheetViewSample
{
    public static void InsertNamedSheetView(string xlsxPath)
    {
        using var document = SpreadsheetDocument.Open(xlsxPath, true);
        var worksheetPart = document.WorkbookPart.GetPartsOfType<WorksheetPart>().First();
        var namedSheetViewsPart = worksheetPart.AddNewPart<NamedSheetViewsPart>();

        namedSheetViewsPart.NamedSheetViews = new(
            new NamedSheetView
            {
                Id = $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}",
                Name = "testview"
            });
        namedSheetViewsPart.NamedSheetViews.AddNamespaceDeclaration("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
    }
}
