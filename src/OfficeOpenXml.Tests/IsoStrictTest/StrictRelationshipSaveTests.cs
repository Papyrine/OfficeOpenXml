// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using System.Text;
using OfficeOpenXml.Packaging;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Saving a strict package writes every relationship with its transitional type, and doesn't bring back a relationship
/// that was removed after the package was opened.
/// </summary>
public class StrictRelationshipSaveTests
{
    const string strictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const string strictMain = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    const string worksheetRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

    [Test]
    public async Task DeletedWorksheetRelationshipIsNotRestoredOnSave()
    {
        using var stream = GetStream(TestDataStorage.O14ISOStrict.Excel.File2D_Rotation_O12_XL_OartEffects_xlsx, true);

        using (var excel = SpreadsheetDocument.Open(stream, true))
        {
            var workbook = excel.WorkbookPart;
            var sheet = workbook.WorksheetParts.Single(_ => _.Uri.OriginalString.EndsWith("sheet3.xml", StringComparison.Ordinal));
            var id = workbook.GetIdOfPart(sheet);

            workbook.Workbook.Descendants<Spreadsheet.Sheet>().Single(_ => _.Id == id).Remove();
            workbook.DeletePart(sheet);
        }

        await Assert.That(DanglingRelationships(stream)).IsEmpty();
        await Assert.That(StrictRelationshipTypes(stream)).IsEmpty();

        using (var excel = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(excel.WorkbookPart.Workbook).IsNotNull();
            await Assert.That(excel.WorkbookPart.WorksheetParts.Count()).IsEqualTo(2);
        }
    }

    [Test]
    public async Task DeletedCalculationChainRelationshipIsNotRestoredOnSave()
    {
        using var stream = CreateStrictWorkbook();

        using (var excel = SpreadsheetDocument.Open(stream, true))
        {
            var workbook = excel.WorkbookPart;
            workbook.DeletePart(workbook.CalculationChainPart);
        }

        await Assert.That(DanglingRelationships(stream)).IsEmpty();

        using (var excel = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(excel.WorkbookPart.Workbook).IsNotNull();
            await Assert.That(excel.WorkbookPart.CalculationChainPart).IsNull();
        }
    }

    [Test]
    public async Task DeletedPackageRelationshipIsNotRestoredOnSave()
    {
        using var stream = CreateStrictWorkbook();

        using (var excel = SpreadsheetDocument.Open(stream, true))
        {
            excel.DeletePart(excel.ExtendedFilePropertiesPart);
        }

        await Assert.That(DanglingRelationships(stream)).IsEmpty();

        using (var excel = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(excel.WorkbookPart.Workbook).IsNotNull();
            await Assert.That(excel.ExtendedFilePropertiesPart).IsNull();
        }
    }

    [Test]
    public async Task IgnoredRelationshipIsTranslatedOnSave()
    {
        using var stream = CreateStrictWorkbook();

        using (var excel = SpreadsheetDocument.Open(stream, true))
        {
            excel.IgnoreCalculationChainPartRelationship();
        }

        await Assert.That(StrictRelationshipTypes(stream)).IsEmpty();
        await Assert.That(DanglingRelationships(stream)).IsEmpty();
    }

    [Test]
    public async Task ReusedRelationshipIdIsNotOverwrittenOnSave()
    {
        using var stream = CreateStrictWorkbook();
        string id;

        using (var excel = SpreadsheetDocument.Open(stream, true))
        {
            var workbook = excel.WorkbookPart;
            id = workbook.GetIdOfPart(workbook.CalculationChainPart);

            workbook.DeletePart(workbook.CalculationChainPart);
            workbook.AddNewPart<WorksheetPart>(id).Worksheet = new(new Spreadsheet.SheetData());
        }

        await Assert.That(DanglingRelationships(stream)).IsEmpty();

        stream.Position = 0;
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        var reused = package.GetPart(new("/xl/workbook.xml", UriKind.Relative)).GetRelationship(id);

        await Assert.That(reused.RelationshipType).IsEqualTo(worksheetRelationship);
    }

    [Test]
    public async Task AllRelationshipsAreTranslatedWhenNothingWasAccessed()
    {
        using var stream = CreateStrictWorkbook();

        using (SpreadsheetDocument.Open(stream, true))
        {
        }

        await Assert.That(StrictRelationshipTypes(stream)).IsEmpty();
    }

    [Test]
    public async Task AllRelationshipsOfFileAreTranslatedWhenNothingWasAccessed()
    {
        using var stream = GetStream(TestDataStorage.O14ISOStrict.Excel.File2D_Rotation_O12_XL_OartEffects_xlsx, true);

        await Assert.That(StrictRelationshipTypes(stream)).IsNotEmpty();

        using (SpreadsheetDocument.Open(stream, true))
        {
        }

        await Assert.That(StrictRelationshipTypes(stream)).IsEmpty();
    }

    static List<string> StrictRelationshipTypes(Stream stream)
    {
        stream.Position = 0;

        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);

        return package.GetRelationships()
            .Concat(ContentParts(package).SelectMany(_ => _.GetRelationships()))
            .Select(_ => _.RelationshipType)
            .Where(_ => _.StartsWith("http://purl.oclc.org/", StringComparison.Ordinal))
            .ToList();
    }

    static List<string> DanglingRelationships(Stream stream)
    {
        stream.Position = 0;

        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);

        var dangling = new List<string>();

        foreach (var relationship in package.GetRelationships().Where(_ => _.TargetMode == TargetMode.Internal))
        {
            var target = PackUriHelper.ResolvePartUri(new("/", UriKind.Relative), relationship.TargetUri);

            if (!package.PartExists(target))
            {
                dangling.Add($"package {relationship.Id} points to missing part {target}");
            }
        }

        foreach (var part in ContentParts(package))
        {
            foreach (var relationship in part.GetRelationships().Where(_ => _.TargetMode == TargetMode.Internal))
            {
                var target = PackUriHelper.ResolvePartUri(part.Uri, relationship.TargetUri);

                if (!package.PartExists(target))
                {
                    dangling.Add($"{part.Uri} {relationship.Id} points to missing part {target}");
                }
            }
        }

        return dangling;
    }

    // Asking a relationships part for its relationships throws
    static List<PackagePart> ContentParts(Package package) =>
        package.GetParts()
            .Where(_ => !_.Uri.OriginalString.EndsWith(".rels", StringComparison.Ordinal))
            .ToList();

    static MemoryStream CreateStrictWorkbook()
    {
        var stream = new MemoryStream();

        using (var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
        {
            var workbook = AddPart(
                package,
                "/xl/workbook.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                $"<workbook xmlns=\"{strictMain}\" xmlns:r=\"{strictRelationships}\" conformance=\"strict\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            AddPart(
                package,
                "/xl/worksheets/sheet1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                $"<worksheet xmlns=\"{strictMain}\"><sheetData/></worksheet>");
            AddPart(
                package,
                "/xl/calcChain.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
                $"<calcChain xmlns=\"{strictMain}\"><c r=\"A1\" i=\"1\"/></calcChain>");
            var properties = AddPart(
                package,
                "/docProps/app.xml",
                "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                "<Properties xmlns=\"http://purl.oclc.org/ooxml/officeDocument/extendedProperties\"/>");

            package.CreateRelationship(workbook.Uri, TargetMode.Internal, $"{strictRelationships}/officeDocument", "rId1");
            package.CreateRelationship(properties.Uri, TargetMode.Internal, $"{strictRelationships}/extendedProperties", "rId2");
            workbook.CreateRelationship(new("worksheets/sheet1.xml", UriKind.Relative), TargetMode.Internal, $"{strictRelationships}/worksheet", "rId1");
            workbook.CreateRelationship(new("calcChain.xml", UriKind.Relative), TargetMode.Internal, $"{strictRelationships}/calcChain", "rId3");
        }

        stream.Position = 0;
        return stream;
    }

    static PackagePart AddPart(Package package, string uri, string contentType, string xml)
    {
        var part = package.CreatePart(new(uri, UriKind.Relative), contentType);
        var bytes = Encoding.UTF8.GetBytes(xml);

        using var partStream = part.GetStream(FileMode.Create, FileAccess.Write);
        partStream.Write(bytes, 0, bytes.Length);

        return part;
    }
}
