global using System.Globalization;
#if NETFRAMEWORK
global using System.Net.Http;
#endif
global using AngleSharp.Dom;
global using AngleSharp.Html.Parser;
global using AngleSharp.Xhtml;
global using OfficeOpenXml;
global using OfficeOpenXml.Packaging;
global using OfficeOpenXml.Wordprocessing;
global using OfficeOpenXml.Html;
global using SpreadsheetCell = OfficeOpenXml.Spreadsheet.Cell;
global using SpreadsheetRun = OfficeOpenXml.Spreadsheet.Run;
global using SpreadsheetRunProperties = OfficeOpenXml.Spreadsheet.RunProperties;
global using SpreadsheetBold = OfficeOpenXml.Spreadsheet.Bold;
global using SpreadsheetItalic = OfficeOpenXml.Spreadsheet.Italic;
global using SpreadsheetUnderline = OfficeOpenXml.Spreadsheet.Underline;
global using SpreadsheetStrike = OfficeOpenXml.Spreadsheet.Strike;
global using SpreadsheetColor = OfficeOpenXml.Spreadsheet.Color;
global using SpreadsheetFontSize = OfficeOpenXml.Spreadsheet.FontSize;
global using SpreadsheetRunFont = OfficeOpenXml.Spreadsheet.RunFont;
global using SpreadsheetText = OfficeOpenXml.Spreadsheet.Text;
