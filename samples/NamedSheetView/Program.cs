// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.
using OfficeOpenXml.Office2021.Excel.NamedSheetViews;
using OfficeOpenXml.Packaging;

namespace AddNamedSheetView
{
    public class Program
    {
        public static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Common.ExampleUtilities.ShowHelp(new string[]
                {
                    "NamedSheetView: ",
                    "Usage: NamedSheetView <filename>",
                    "Where: <filename> is the .xlsx file in which to add a named sheet view.",
                });
            }
            else if (Common.ExampleUtilities.CheckIfFilesExist(args))
            {
                InsertNamedSheetView(args[0]);
            }
        }

        public static void InsertNamedSheetView(string xlsxPath)
        {
            if (xlsxPath == null)
            {
                throw new ArgumentNullException(nameof(xlsxPath));
            }

            using (var spreadsheetDocument = SpreadsheetDocument.Open(xlsxPath, true))
            {
                var worksheetPart = spreadsheetDocument.WorkbookPart.GetPartsOfType<WorksheetPart>().First();
                var namedSheetViewsPart = worksheetPart.AddNewPart<NamedSheetViewsPart>();

                var namedSheetView = new NamedSheetView();
                namedSheetView.Id = "{" + System.Guid.NewGuid().ToString().ToUpper() + "}";
                namedSheetView.Name = "testview";

                namedSheetViewsPart.NamedSheetViews = new NamedSheetViews(
                    namedSheetView);
                namedSheetViewsPart.NamedSheetViews.AddNamespaceDeclaration("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
            }
        }
    }
}
