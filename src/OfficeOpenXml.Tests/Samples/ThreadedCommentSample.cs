// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using OfficeOpenXml.Office2019.Excel.ThreadedComments;
using OfficeOpenXml.Office2021.MipLabelMetaData;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;

namespace Samples;

/// <summary>
/// Creates a workbook with a threaded comment on cell A1.
/// </summary>
public static class ThreadedCommentSample
{
    const string sheetName = "commentSheet";

    public static void Create(string path)
    {
        using var document = ExampleUtilities.CreateSpreadsheetWorkbook(path, sheetName)!;
        ExampleUtilities.InsertText(document, sheetName, "Please comment on this cell.", "A", 1);
        AddProperties(document);

        var worksheetPart = ExampleUtilities.GetSheet(document, sheetName);
        AddLegacyDrawing(worksheetPart);
        AddThreadedComment(document.WorkbookPart!, worksheetPart, "A1", "Ok, here's a threaded comment!");
    }

    #region AddThreadedComment

    static void AddThreadedComment(WorkbookPart workbookPart, WorksheetPart worksheetPart, string cell, string text)
    {
        var personId = NewId();
        var commentId = NewId();

        // The user id and provider come from the identity service of the organization.
        // CT_Person in [MS-XLSX] has the formats. With PeoplePicker, the id is an email address.
        workbookPart.AddNewPart<WorkbookPersonPart>().PersonList = new(
            new Person
            {
                Id = personId,
                DisplayName = "Jose Contoso",
                UserId = "j.contoso@example.com",
                ProviderId = "PeoplePicker"
            });

        // The comment that older versions of Excel show. The author name links it to the threaded comment
        worksheetPart.AddNewPart<WorksheetCommentsPart>().Comments = new(
            new Authors(new Author($"tc={commentId}")),
            new CommentList(
                new Comment(new CommentText(new Text($"Comment: {text}")))
                {
                    Reference = cell,
                    AuthorId = 0,
                    ShapeId = 0,
                    Guid = commentId
                }));

        worksheetPart.AddNewPart<WorksheetThreadedCommentsPart>().ThreadedComments = new(
            new ThreadedComment(new ThreadedCommentText(text))
            {
                Id = commentId,
                Ref = cell,
                PersonId = personId,
                DT = DateTime.UtcNow
            });
    }

    static string NewId() =>
        $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}";

    #endregion

    // The box that older versions of Excel show the comment in
    static void AddLegacyDrawing(WorksheetPart worksheetPart)
    {
        var drawingPart = worksheetPart.AddNewPart<VmlDrawingPart>("rId1");
        WriteXml(
            drawingPart,
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"> <o:shapelayout v:ext=\"edit\"> <o:idmap v:ext=\"edit\" data=\"1\"/> </o:shapelayout><v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"> <v:stroke joinstyle=\"miter\"/> <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/> </v:shapetype><v:shape id=\"_x0000_s1025\" type=\"#_x0000_t202\" style='position:absolute; margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1; visibility:hidden' fillcolor=\"infoBackground [80]\" strokecolor=\"none [81]\" o:insetmode=\"auto\"> <v:fill color2=\"infoBackground [80]\"/> <v:shadow color=\"none [81]\" obscured=\"t\"/> <v:path o:connecttype=\"none\"/> <v:textbox style='mso-direction-alt:auto'> <div style='text-align:left'></div> </v:textbox> <x:ClientData ObjectType=\"Note\"> <x:MoveWithCells/> <x:SizeWithCells/> <x:Anchor> 1, 15, 0, 2, 3, 31, 4, 1</x:Anchor> <x:AutoFill>False</x:AutoFill> <x:Row>0</x:Row> <x:Column>0</x:Column> </x:ClientData> </v:shape></xml>");
        worksheetPart.Worksheet!.AddChild(
            new LegacyDrawing
            {
                Id = "rId1"
            });
    }

    static void AddProperties(SpreadsheetDocument document)
    {
        WriteXml(
            document.AddCoreFilePropertiesPart(),
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?> <cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"> <cp:lastModifiedBy>Jose Contose</cp:lastModifiedBy> <dcterms:modified xsi:type=\"dcterms:W3CDTF\">2022-03-01T18:55:39Z</dcterms:modified> </cp:coreProperties>");
        WriteXml(
            document.AddExtendedFilePropertiesPart(),
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?> <Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"> <Application>Microsoft Excel</Application> <DocSecurity>0</DocSecurity> <ScaleCrop>false</ScaleCrop> <HeadingPairs> <vt:vector size=\"2\" baseType=\"variant\"> <vt:variant> <vt:lpstr>Worksheets</vt:lpstr> </vt:variant> <vt:variant> <vt:i4>1</vt:i4> </vt:variant> </vt:vector> </HeadingPairs> <TitlesOfParts> <vt:vector size=\"1\" baseType=\"lpstr\"> <vt:lpstr>commentSheet</vt:lpstr> </vt:vector> </TitlesOfParts> <LinksUpToDate>false</LinksUpToDate> <SharedDoc>false</SharedDoc> <HyperlinksChanged>false</HyperlinksChanged> <AppVersion>16.0300</AppVersion> </Properties>");

        // The ids of a sensitivity label, and of the Azure AD tenant that it is from
        document.AddLabelInfoPart().ClassificationLabelList = new(
            new ClassificationLabel
            {
                Id = "{f42aa342-8706-4288-bd11-ebb85995028c}",
                SiteId = "{72f988bf-86f1-41af-91ab-2d7cd011db47}",
                Method = "Standard",
                Enabled = true,
                ContentBits = 0,
                Removed = false
            });
    }

    static void WriteXml(OpenXmlPart part, string xml)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create));
        writer.Write(xml);
    }
}
