# OfficeOpenXml

Work with Office Word, Excel, and PowerPoint documents using strongly-typed .NET APIs.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). It is not maintained or supported by Microsoft. This one package replaces `DocumentFormat.OpenXml`, `DocumentFormat.OpenXml.Framework`, `DocumentFormat.OpenXml.Features` and `DocumentFormat.OpenXml.Linq`. When moving from those, also replace `DocumentFormat.OpenXml` with `OfficeOpenXml` in the code.

## Getting started

Create a simple Word document:

```csharp
using (var doc = WordprocessingDocument.Create("example.docx", WordprocessingDocumentType.Document))
{
    var mainPart = doc.AddMainDocumentPart();
    mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text("Hello, Open XML!")))));
}
```

Query it with LINQ to XML:

```csharp
using (var doc = WordprocessingDocument.Open("example.docx", false))
{
    var xDoc = doc.MainDocumentPart!.GetXDocument();
    var paragraphs = xDoc.Descendants(W.p);
}
```

## Word documents without the XML

`OfficeOpenXml.Word` builds and reads Word documents, and takes care of details such as the order of elements, units and built-in styles:

```csharp
using var document = OfficeOpenXml.Word.Document.Create();
document.Body.AddParagraph("Hello, Word!");
var bytes = document.ToArray();
```

## Files written as a stream

On .NET 10 and later, `OfficeOpenXml.Streaming` writes Word, Excel and PowerPoint files to streams that can't seek, such as HTTP responses, without holding the whole file in memory.

## HTML to Word and Excel

A second package, [OfficeOpenXml.Html](https://www.nuget.org/packages/OfficeOpenXml.Html), converts HTML to Word documents and to rich text in Excel cells. It needs .NET 10 or later.

## Documentation and feedback

- How-to guides: [files and parts](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/HowToPackages.md), [Word](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/HowToWord.md), [Excel](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/HowToExcel.md) and [PowerPoint](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/HowToPowerPoint.md)
- Upgrading from OpenXmlKit: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/UpgradeFromOpenXmlKit.md
- Upgrading from OpenXmlHtml: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/UpgradeFromOpenXmlHtml.md
- Word documents: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Word.md
- Streaming: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Streaming.md
- HTML: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md
- Official SDK docs: https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk
- Source: https://github.com/Papyrine/OfficeOpenXml
- Samples: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Samples.md
- Issues and feature requests: https://github.com/Papyrine/OfficeOpenXml/issues
