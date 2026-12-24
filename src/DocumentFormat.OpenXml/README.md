# OfficeOpenXml

Work with Office Word, Excel, and PowerPoint documents using strongly-typed .NET APIs.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). The types are still in the `DocumentFormat.OpenXml` namespaces.

## Getting started

Create a simple Word document:

```csharp
using (var doc = WordprocessingDocument.Create("example.docx", WordprocessingDocumentType.Document))
{
    var mainPart = doc.AddMainDocumentPart();
    mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text("Hello, Open XML!")))));
}
```

## Documentation and feedback

- Official SDK docs: https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk
- Source: https://github.com/Papyrine/OfficeOpenXml
- Samples: https://github.com/Papyrine/OfficeOpenXml/tree/main/samples
- Issues and feature requests: https://github.com/Papyrine/OfficeOpenXml/issues
