using OfficeOpenXml.Office.Excel;
using OfficeOpenXml.Spreadsheet;
using Wordprocessing = OfficeOpenXml.Wordprocessing;

/// <summary>
/// What changing the type to one without macros does with the parts that have to do with macros, but aren't a VBA project.
/// Excel refuses a workbook without macros when it has a macro sheet or a name of a macro. All the others are allowed.
/// </summary>
public class OtherMacrosTests
{
    [Test]
    [Arguments(SpreadsheetDocumentType.Workbook)]
    [Arguments(SpreadsheetDocumentType.Template)]
    public async Task MacroSheetsBecomeWorksheets(SpreadsheetDocumentType type)
    {
        using var stream = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            document.ChangeDocumentType(type);
        }

        await CheckMacrosAreGone(stream);
        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(document.DocumentType).IsEqualTo(type);

            var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document).Select(_ => _.Description);
            await Assert.That(errors).IsEmpty();

            // The names of cells stay, and they still refer to the same sheet
            var workbookPart = document.WorkbookPart!;
            var names = workbookPart.Workbook!.DefinedNames!.Elements<DefinedName>().Select(_ => $"{_.Name}: {_.Text}");
            await Assert.That(names).IsEquivalentTo(["Cells: 'Macros 1'!$A$1"], CollectionOrdering.Matching);
            var sheets = workbookPart.Workbook.Sheets!.Elements<Sheet>().Select(_ => $"{_.Name} {_.Id}");
            await Assert.That(sheets).IsEquivalentTo(["Macros 1 macros1", "Macros 2 macros2", "Sheet sheet"], CollectionOrdering.Matching);

            foreach (var id in new[] { "macros1", "macros2" })
            {
                var part = (WorksheetPart) workbookPart.GetPartById(id);
                var worksheet = part.Worksheet!;

                // Cells with a formula are gone, and the others stay
                await Assert.That(worksheet.Descendants<Cell>()).HasSingleItem();
                await Assert.That(worksheet.Descendants<Cell>().Single().CellValue!.Text).IsEqualTo("5");
                await Assert.That(worksheet.Descendants<SheetView>().Single().ShowFormulas).IsNull();
                await Assert.That(worksheet.Descendants<SheetView>().Single().TabSelected!.Value).IsTrue();
                await Assert.That(worksheet.MCAttributes!.Ignorable!.Value).IsEqualTo("x14ac");

                // Drawings and other parts of the sheet move to the worksheet
                await Assert.That(worksheet.GetFirstChild<LegacyDrawing>()!.Id!.Value).IsEqualTo("drawing");
                await Assert.That(part.GetPartById("drawing")).IsTypeOf<VmlDrawingPart>();
                await Assert.That(part.GetExternalRelationship("external").Uri.OriginalString).IsEqualTo("http://localhost/");
            }
        }
    }

    [Test]
    [Arguments(SpreadsheetDocumentType.MacroEnabledTemplate)]
    [Arguments(SpreadsheetDocumentType.AddIn)]
    public async Task MacroSheetsStayInTypesWithMacros(SpreadsheetDocumentType type)
    {
        using var stream = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            document.ChangeDocumentType(type);
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            var workbookPart = document.WorkbookPart!;
            await Assert.That(workbookPart.MacroSheetParts).HasSingleItem();
            await Assert.That(workbookPart.InternationalMacroSheetParts).HasSingleItem();
            await Assert.That(workbookPart.Workbook!.DefinedNames!.Elements<DefinedName>().Count()).IsEqualTo(2);
        }
    }

    /// <summary>
    /// The parts change at once, so what else belongs to that is written as well. Changes that the caller made are only
    /// saved when they ask for it.
    /// </summary>
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task MacroSheetsWithoutAutoSave(bool changed)
    {
        using var stream = CreateWorkbook();
        using (var document = SpreadsheetDocument.Open(stream, true, new() { AutoSave = false }))
        {
            if (changed)
            {
                document.WorkbookPart!.Workbook!.Sheets!.GetFirstChild<Sheet>()!.Name = "Changed";
            }

            document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
            await Assert.That(document.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>()).HasSingleItem();
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            var workbookPart = document.WorkbookPart!;
            await Assert.That(((WorksheetPart) workbookPart.GetPartById("macros1")).Worksheet!.Descendants<Cell>()).HasSingleItem();
            await Assert.That(workbookPart.Workbook!.Sheets!.GetFirstChild<Sheet>()!.Name!.Value).IsEqualTo("Macros 1");
            await Assert.That(workbookPart.Workbook.DefinedNames!.Elements<DefinedName>().Count()).IsEqualTo(changed ? 2 : 1);
        }
    }

    [Test]
    public async Task MacroSheetsThatAreNotSavedYet()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
        {
            FillWorkbook(document.AddWorkbookPart());
            document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
        }

        await CheckMacrosAreGone(stream);
        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            var worksheetPart = (WorksheetPart) document.WorkbookPart!.GetPartById("macros1");
            await Assert.That(worksheetPart.Worksheet!.Descendants<Cell>()).HasSingleItem();
        }
    }

    [Test]
    public async Task NamesOfMacrosWithoutAMacroSheet()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
        {
            document.AddWorkbookPart().Workbook = new(
                new Sheets(),
                new DefinedNames(
                    new DefinedName("[1]Macros!$A$1") { Name = "Run", Xlm = true, Function = true }));
        }

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            // The list can't be empty
            await Assert.That(document.WorkbookPart!.Workbook!.DefinedNames).IsNull();
        }
    }

    [Test]
    public async Task EmptyMacroSheets()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new(new Sheets());
            workbookPart.AddNewPart<MacroSheetPart>("macros1");
            workbookPart.AddNewPart<InternationalMacroSheetPart>("macros2");
        }

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            foreach (var part in document.WorkbookPart!.Parts)
            {
                await Assert.That(((WorksheetPart) part.OpenXmlPart).Worksheet!.GetFirstChild<SheetData>()).IsNotNull();
            }
        }
    }

    /// <summary>
    /// Excel writes these to a workbook without macros too, and opens such a workbook.
    /// </summary>
    [Test]
    public async Task ExcelKeepsDialogSheetsAndToolbars()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new(new Sheets());
            workbookPart.AddNewPart<DialogsheetPart>().DialogSheet = new();
            workbookPart.AddNewPart<ExcelAttachedToolbarsPart>().FeedData(new MemoryStream([1, 2, 3]));
            document.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(document.WorkbookPart!.DialogsheetParts).HasSingleItem();
            await Assert.That(document.WorkbookPart.ExcelAttachedToolbarsPart).IsNotNull();
        }
    }

    /// <summary>
    /// These have the shortcuts and toolbars of a document or template. Most run commands of Word, and Word writes them to
    /// files without macros too.
    /// </summary>
    [Test]
    public async Task WordKeepsShortcutsAndToolbars()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.MacroEnabledTemplate))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Wordprocessing.Body());
            var customizations = main.AddNewPart<CustomizationPart>();
            customizations.TemplateCommandGroup = new();
            customizations.AddNewPart<WordAttachedToolbarsPart>().FeedData(new MemoryStream([1, 2, 3]));
            document.ChangeDocumentType(WordprocessingDocumentType.Template);
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.MainDocumentPart!.CustomizationPart!.TemplateCommandGroup).IsNotNull();
            await Assert.That(document.MainDocumentPart.CustomizationPart.WordAttachedToolbarsPart).IsNotNull();
        }
    }

    static MemoryStream CreateWorkbook()
    {
        var stream = new MemoryStream();
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook);
        FillWorkbook(document.AddWorkbookPart());
        return stream;
    }

    static void FillWorkbook(WorkbookPart workbookPart)
    {
        workbookPart.AddNewPart<WorksheetPart>("sheet").Worksheet = new(new SheetData());

        var macroSheetPart = workbookPart.AddNewPart<MacroSheetPart>("macros1");
        macroSheetPart.Macrosheet = CreateMacroSheet();
        AddRelationships(macroSheetPart);

        // Excel has other macro sheets for macros in the language of the user. This part has no property for the root element.
        var internationalPart = workbookPart.AddNewPart<InternationalMacroSheetPart>("macros2");
        using (var partStream = internationalPart.GetStream(FileMode.Create))
        {
            CreateMacroSheet().Save(partStream);
        }

        AddRelationships(internationalPart);

        workbookPart.Workbook = new(
            new BookViews(new WorkbookView()),
            new Sheets(
                new Sheet { Name = "Macros 1", SheetId = 1, Id = "macros1" },
                new Sheet { Name = "Macros 2", SheetId = 2, Id = "macros2" },
                new Sheet { Name = "Sheet", SheetId = 3, Id = "sheet" }),
            new DefinedNames(
                new DefinedName("'Macros 1'!$A$2") { Name = "Run", Xlm = true, Function = true },
                new DefinedName("'Macros 1'!$A$1") { Name = "Cells" }));
    }

    static void AddRelationships(OpenXmlPart part)
    {
        using (var drawing = part.AddNewPart<VmlDrawingPart>("drawing").GetStream(FileMode.Create))
        {
            drawing.WriteByte(1);
        }

        part.AddExternalRelationship("urn:external", new("http://localhost/"), "external");
    }

    static Macrosheet CreateMacroSheet()
    {
        var macroSheet = new Macrosheet(
            new SheetViews(
                new SheetView { ShowFormulas = true, TabSelected = true, WorkbookViewId = 0 }),
            new SheetData(
                new Row(
                    new Cell { CellReference = "A1", CellValue = new("5") }) { RowIndex = 1 },
                new Row(
                    new Cell { CellReference = "A2", CellFormula = new("RETURN(A1)"), CellValue = new("5") }) { RowIndex = 2 }),
            new LegacyDrawing { Id = "drawing" });
        macroSheet.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        macroSheet.AddNamespaceDeclaration("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
        macroSheet.MCAttributes = new() { Ignorable = "x14ac" };
        return macroSheet;
    }

    // What the package itself says, which is what Office goes by
    static async Task CheckMacrosAreGone(Stream stream)
    {
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        await Assert.That(package.GetParts().Select(_ => _.ContentType).Where(_ => _.Contains("macrosheet"))).IsEmpty();
    }
}
