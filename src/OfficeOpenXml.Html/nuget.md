# OfficeOpenXml.Html

Converts HTML to Word and Excel content, for use with the [OfficeOpenXml](https://www.nuget.org/packages/OfficeOpenXml) package. It parses the HTML with [AngleSharp](https://github.com/AngleSharp/AngleSharp) and writes native elements, so the files don't need Word to convert anything when they are opened.

It needs .NET 10 or later. The `OfficeOpenXml` package also supports .NET Framework, but this one doesn't. Both packages always have the same version.

This was the OpenXmlHtml package, which uses `DocumentFormat.OpenXml`. To move from it, see [Upgrading from OpenXmlHtml](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/UpgradeFromOpenXmlHtml.md).

## Word

Convert HTML to a docx file:

```csharp
using var stream = new MemoryStream();
WordHtmlConverter.ConvertToDocx("<h1>Report</h1><p>Some <b>bold</b> text.</p>", stream);
```

Or add it to the body of a document that is open:

```csharp
WordHtmlConverter.AppendHtml(mainPart.Document.Body!, "<p>Hello <i>world</i></p>", mainPart);
```

## Excel

Put HTML in a cell as rich text:

```csharp
var cell = new Cell();
SpreadsheetHtmlConverter.SetCellHtml(cell, "<b>Bold</b> and <i>italic</i>");
```

## More

* [Documentation](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md)
* [Supported HTML elements and CSS properties](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/html-features.md)
