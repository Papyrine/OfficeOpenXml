// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#if NETFRAMEWORK

using System.Security;
using System.Security.Policy;
using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;

namespace Samples;

/// <summary>
/// On .NET Framework, saving a large document needs isolated storage. That throws an IsolatedStorageException in an
/// AppDomain without enough evidence, which add-ins and extensions can be hosted in. The workaround is to do the work in
/// another AppDomain that has it.
/// </summary>
public static class IsolatedStorageSample
{
    /// <summary>
    /// Creates an extension the way a host might, in an AppDomain without any evidence.
    /// </summary>
    public static IExtension CreateInHost<T>(string domainName)
        where T : MarshalByRefObject, IExtension
    {
        var domain = AppDomain.CreateDomain(domainName, new());
        return (IExtension) domain.CreateInstanceAndUnwrap(typeof(T).Assembly.FullName, typeof(T).FullName);
    }

    public interface IExtension
    {
        void Run();
    }

    public class Extension : MarshalByRefObject, IExtension
    {
        public void Run() => CreateLargeWorkbook();
    }

    #region IsolatedStorageWorkaround

    public class ExtensionWithAppDomain : MarshalByRefObject, IExtension
    {
        readonly IExtension inner;

        public ExtensionWithAppDomain()
        {
            var evidence = new Evidence();
            evidence.AddHostEvidence(new Zone(SecurityZone.MyComputer));

            var domain = AppDomain.CreateDomain($"{AppDomain.CurrentDomain.FriendlyName}_Evidence", evidence);
            inner = (IExtension) domain.CreateInstanceAndUnwrap(typeof(Extension).Assembly.FullName, typeof(Extension).FullName);
        }

        public void Run() => inner.Run();
    }

    #endregion

    static void CreateLargeWorkbook()
    {
        var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new();
            workbookPart.Workbook = new(
                new Sheets(
                    new Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = 1,
                        Name = "Test Sheet"
                    }));
        }

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var worksheetPart = document.WorkbookPart.WorksheetParts.First();
            var sheetData = worksheetPart.Worksheet.AppendChild(new SheetData());
            var text = new string('h', 1_000_000);
            for (var i = 1; i < 10; i++)
            {
                sheetData.AppendChild(
                    new Row(
                        new Cell
                        {
                            CellValue = new(text)
                        }));
            }
        }
    }
}

#endif
