# OfficeOpenXml

Work with Office Word, Excel, and PowerPoint documents using strongly-typed .NET APIs.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). This one package replaces `DocumentFormat.OpenXml`, `DocumentFormat.OpenXml.Framework`, `DocumentFormat.OpenXml.Features` and `DocumentFormat.OpenXml.Linq`. When moving from those, also replace `DocumentFormat.OpenXml` with `OfficeOpenXml` in the code.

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

## Documentation and feedback

- Official SDK docs: https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk
- Source: https://github.com/Papyrine/OfficeOpenXml
- Samples: https://github.com/Papyrine/OfficeOpenXml/tree/main/samples
- Issues and feature requests: https://github.com/Papyrine/OfficeOpenXml/issues
