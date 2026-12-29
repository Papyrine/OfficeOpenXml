// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Office.Excel;
using OfficeOpenXml.Spreadsheet;

/// <summary>
/// Excel refuses to open a workbook with macro sheets, or with names of their macros, when the type of the workbook doesn't
/// allow macros. This does what Excel does when it saves such a workbook without macros: each macro sheet becomes a
/// worksheet without the cells that have a formula, and the names of macros are left out.
/// </summary>
static class MacroSheets
{
    public static void Remove(WorkbookPart workbookPart)
    {
        foreach (var part in workbookPart.Parts.Select(_ => _.OpenXmlPart).ToList())
        {
            if (part is MacroSheetPart or InternationalMacroSheetPart)
            {
                Replace(workbookPart, part);
            }
        }

        RemoveNames(workbookPart);
    }

    // The worksheet gets the relationship ID of the macro sheet. So the list of sheets doesn't change, nor does what
    // refers to a sheet by its position in that list, such as names and views.
    static void Replace(WorkbookPart workbookPart, OpenXmlPart macroSheetPart)
    {
        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        foreach (var child in macroSheetPart.Parts)
        {
            worksheetPart.AddPart(child.OpenXmlPart, child.RelationshipId);
        }

        foreach (var external in macroSheetPart.ExternalRelationships)
        {
            worksheetPart.AddExternalRelationship(external.RelationshipType, external.Uri, external.Id);
        }

        foreach (var hyperlink in macroSheetPart.HyperlinkRelationships)
        {
            worksheetPart.AddHyperlinkRelationship(hyperlink.Uri, hyperlink.IsExternal, hyperlink.Id);
        }

        // Saved here, because the caller doesn't know about the new part, and saving can be left to them
        worksheetPart.Worksheet = CreateWorksheet(macroSheetPart);
        worksheetPart.Worksheet.Save();

        var id = workbookPart.GetIdOfPart(macroSheetPart);
        workbookPart.DeletePart(macroSheetPart);
        workbookPart.ChangeIdOfPart(worksheetPart, id);
    }

    static Worksheet CreateWorksheet(OpenXmlPart macroSheetPart)
    {
        var worksheet = new Worksheet();
        var macroSheet = GetMacroSheet(macroSheetPart);
        foreach (var (prefix, uri) in macroSheet.NamespaceDeclarations)
        {
            worksheet.AddNamespaceDeclaration(prefix, uri);
        }

        worksheet.MCAttributes = macroSheet.MCAttributes;

        // All children of a macro sheet are allowed in a worksheet, in the same order
        foreach (var child in macroSheet.ChildElements.ToList())
        {
            child.Remove();
            worksheet.AppendChild(child);
        }

        if (worksheet.GetFirstChild<SheetData>() is null)
        {
            worksheet.AddChild(new SheetData());
        }

        foreach (var cell in worksheet.Descendants<Cell>().Where(_ => _.CellFormula is not null).ToList())
        {
            cell.Remove();
        }

        // Macro sheets show the formulas of their cells
        foreach (var view in worksheet.Descendants<SheetView>())
        {
            view.ShowFormulas = null;
        }

        return worksheet;
    }

    static Macrosheet GetMacroSheet(OpenXmlPart part)
    {
        if (part is MacroSheetPart { Macrosheet: { } macroSheet })
        {
            return macroSheet;
        }

        // International macro sheets have the same root element, but their part has no property for it
        macroSheet = new();
        macroSheet.LoadFromPart(part);
        return macroSheet;
    }

    static void RemoveNames(WorkbookPart workbookPart)
    {
        // Without automatic saving, changes of the caller are only saved when they do that
        var hasUnsavedChanges = workbookPart.IsRootElementLoaded && workbookPart.Workbook!.IsChanged();
        if (workbookPart.Workbook is not { DefinedNames: { } names } workbook)
        {
            return;
        }

        var macros = names
            .Elements<DefinedName>()
            .Where(_ => _.Xlm is { HasValue: true, Value: true })
            .ToList();
        if (macros.Count == 0)
        {
            return;
        }

        foreach (var macro in macros)
        {
            macro.Remove();
        }

        if (!names.HasChildren)
        {
            names.Remove();
        }

        if (!hasUnsavedChanges)
        {
            workbook.Save();
        }
    }
}
