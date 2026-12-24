// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;
using X15 = OfficeOpenXml.Office2013.Excel;
using X15ac = OfficeOpenXml.Office2013.ExcelAc;

namespace OfficeOpenXml.Tests.WorkBookPr
{
    public class TestEntities
    {
        string WorkbookPrExtUri { get; set; }

        string AbsolutePathUri { get; set; }

        public TestEntities(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookProperties = package.WorkbookPart.Workbook.Descendants<X15.WorkbookProperties>().FirstOrDefault();
                if (workbookProperties is null)
                {
                    throw new Exception("Unable to obtain the X15.WorkbookProperties.");
                }

                var workbookExtension = (WorkbookExtension)workbookProperties.Parent;
                WorkbookPrExtUri = workbookExtension.Uri;

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                if (absolutePath is null)
                {
                    throw new Exception("Unable to obtain the X15ac.AbsolutePath.");
                }

                AbsolutePathUri = absolutePath.Url;
            }
        }

        /// <summary>
        /// Editing workbookPr element
        /// </summary>
        internal async Task EditElements(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookExtensionList = package.WorkbookPart.Workbook.Descendants<WorkbookExtensionList>().Single();
                var workbookProperties = workbookExtensionList.Descendants<X15.WorkbookProperties>().Single();
                workbookProperties.ChartTrackingReferenceBase.Value = false;

                Console.WriteLine("Edited ChartTrackingReferenceBase value.");

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                await Assert.That(absolutePath is not null).IsTrue().Because("Unable to obtain the X15ac.AbsolutePath.");
                absolutePath.Url = string.Empty;
            }
        }

        /// <summary>
        /// Verifying the workbookPr element the existence
        /// </summary>
        /// <param name="stream">Target Excel stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyElements(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookExtensionList = package.WorkbookPart.Workbook.Descendants<WorkbookExtensionList>().Single();
                var workbookProperties = workbookExtensionList.Descendants<X15.WorkbookProperties>().Single();

                await Assert.That(workbookProperties.ChartTrackingReferenceBase.Value).IsFalse().Because("UnChanged in the ChartTrackingReferenceBase attribute value on workbookPr element.");

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                await Assert.That(absolutePath).IsNotNull();
                await Assert.That((string)absolutePath.Url).IsEqualTo(string.Empty);
            }
        }

        /// <summary>
        /// Deleting workbookPr element
        /// </summary>
        /// <param name="stream">Target Excel stream</param>
        /// <param name="log">Logger</param>
        internal void DeleteElements(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookExtensionList = package.WorkbookPart.Workbook.Descendants<WorkbookExtensionList>().Single();
                var workbookProperties = workbookExtensionList.Descendants<X15.WorkbookProperties>().Single();
                workbookProperties.Remove();

                var workbookExtension = workbookExtensionList.Descendants<WorkbookExtension>().Where(e => e.Uri == WorkbookPrExtUri).Single();
                workbookExtension.Remove();

                Console.WriteLine("Deleted workbookPr element.");

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                absolutePath.Remove();
                Console.WriteLine("Deleted AbsolutePath element.");
            }
        }

        /// <summary>
        /// Verifying the workbookPr element the deleting
        /// </summary>
        /// <param name="stream">Target Excel stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyDeleteElements(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookExtensionNum = package.WorkbookPart.Workbook.Descendants<WorkbookExtension>().Where(e => e.Uri == WorkbookPrExtUri).Count();
                await Assert.That(workbookExtensionNum).IsEqualTo(0);

                var workbookPrCount = package.WorkbookPart.Workbook.Descendants<X15.WorkbookProperties>().Count();
                await Assert.That(workbookPrCount).IsEqualTo(0);

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                await Assert.That(absolutePath is null).IsTrue().Because("X15ac.AbsolutePath element is not deleted.");
            }
        }

        /// <summary>
        /// Append the workbookpr element
        /// </summary>
        /// <param name="stream">Target excel stream</param>
        /// <param name="log">Logger</param>
        internal void AddElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                package.WorkbookPart.Workbook.AbsolutePath = null;
                var absolutePath = new X15ac.AbsolutePath
                {
                    Url = AbsolutePathUri
                };
                absolutePath.AddNamespaceDeclaration("x15ac", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac");

                var alternateContentChoice = new AlternateContentChoice
                {
                    Requires = "x15"
                };
                alternateContentChoice.Append(absolutePath);
                Console.WriteLine("Added AbsolutePath element.");

                var alternateContent = new AlternateContent();
                alternateContent.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
                alternateContent.Append(alternateContentChoice);

                package.WorkbookPart.Workbook.InsertAfter(alternateContent, package.WorkbookPart.Workbook.Descendants<WorkbookProperties>().First());
                Console.WriteLine("Added AlternateContentChoice element.");

                var workbookExtensionList = package.WorkbookPart.Workbook.Descendants<WorkbookExtensionList>().Single();
                var workbookExtension = new WorkbookExtension
                {
                    Uri = WorkbookPrExtUri
                };
                workbookExtension.AddNamespaceDeclaration("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");

                var workbookProperties = new X15.WorkbookProperties();
                workbookProperties.ChartTrackingReferenceBase = false;

                workbookExtension.AppendChild<X15.WorkbookProperties>(workbookProperties);
                workbookExtensionList.AppendChild<WorkbookExtension>(workbookExtension);

                Console.WriteLine("Added workbookPr element.");
            }
        }

        /// <summary>
        /// Verifying the workbookPr element the appending
        /// </summary>
        /// <param name="stream">Target Excel stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyAddElements(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
                   }))
            {
                var workbookExtensionList = package.WorkbookPart.Workbook.Descendants<WorkbookExtensionList>().Single();
                var workbookPrNum = workbookExtensionList.Descendants<X15.WorkbookProperties>().Count();
                await Assert.That(workbookPrNum).IsEqualTo(1);

                var absolutePath = package.WorkbookPart.Workbook.AbsolutePath;
                await Assert.That(absolutePath is not null).IsTrue().Because("Missing X15ac.AbsolutePath element.");
            }
        }
    }
}
