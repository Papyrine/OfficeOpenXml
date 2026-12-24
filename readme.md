# OfficeOpenXml

[![Build](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml/badge.svg)](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml)

A .NET library for reading, writing and validating Word, Excel and PowerPoint files (docx, xlsx and pptx). Office is not required.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). It is not maintained or supported by Microsoft.

The API is low level. It has a class for each XML element in the file formats, so using it well takes some knowledge of [how the formats work](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk).


## NuGet package

Everything is in one package, `OfficeOpenXml`. It is not on NuGet yet. The first release will be 1.0.0.

It supports .NET 10 and later, and .NET Framework 4.7.2 and later.


## Usage


### Create a Word document

```cs
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using var document = WordprocessingDocument.Create("sample.docx", WordprocessingDocumentType.Document);
var mainPart = document.AddMainDocumentPart();
mainPart.Document = new Document(
    new Body(
        new Paragraph(
            new Run(
                new Text("Hello")))));
```


### Read a Word document

```cs
using var document = WordprocessingDocument.Open("sample.docx", isEditable: false);
var body = document.MainDocumentPart!.Document!.Body!;
foreach (var paragraph in body.Elements<Paragraph>())
{
    Console.WriteLine(paragraph.InnerText);
}
```


### Validate a document

`OpenXmlValidator` is in the `DocumentFormat.OpenXml.Validation` namespace. Pass the Office version to check against, because the default is Office 2007.

```cs
using var document = WordprocessingDocument.Open("sample.docx", isEditable: false);
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
foreach (var error in validator.Validate(document))
{
    Console.WriteLine($"{error.Path?.XPath}: {error.Description}");
}
```


### Query a document with LINQ to XML

Any part can also be read as an `XDocument`. The element and attribute names are in classes named after the usual namespace prefixes, such as `W` for Word.

```cs
using DocumentFormat.OpenXml.Linq;

using var document = WordprocessingDocument.Open("sample.docx", isEditable: false);
var xml = document.MainDocumentPart!.GetXDocument();
foreach (var text in xml.Descendants(W.t))
{
    Console.WriteLine(text.Value);
}
```

For more, see the [samples](samples).


## Moving from the Open XML SDK

Replace all of the `DocumentFormat.OpenXml` package references with `OfficeOpenXml`, which also includes the Framework, Features and Linq packages. The namespaces and types have the same names, so code should not need to change.

Check these first:

* .NET 8, .NET 9 and .NET Standard are not supported.
* If another package in the project depends on `DocumentFormat.OpenXml`, every type exists twice and the project won't compile. There is [a workaround](docs/Differences.md#packages-and-assemblies).

[Differences from Open-XML-SDK](docs/Differences.md) has the full list.


## Documentation

* [Microsoft's Open XML SDK documentation](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk) also applies to this fork, apart from the package names. It has how-to guides for [Word](https://learn.microsoft.com/en-us/office/open-xml/word/overview), [Excel](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/overview) and [PowerPoint](https://learn.microsoft.com/en-us/office/open-xml/presentation/overview).
* [Features](docs/Features.md) explains how to extend documents and parts with custom behavior.
* [Diagnostics](docs/Diagnostics.md) lists the warnings for experimental APIs.


## Known issues

* On .NET, parts are held in memory uncompressed while a document is open for editing, so large documents can use a lot of memory. This is a [.NET limitation](https://github.com/dotnet/runtime/issues/1544).
* On .NET Framework, editing a large document can throw an `IsolatedStorageException` when the code runs in an `AppDomain` without enough evidence, such as in some add-ins. There is a [sample with a workaround](samples/IsolatedStorageExceptionWorkaround).


## Building

Requires the [.NET 10 SDK](https://dotnet.microsoft.com/download). The .NET Framework tests only run on Windows.

```
dotnet build
dotnet test
```


## License

[MIT](LICENSE). Most of the code comes from the Open XML SDK, by Microsoft and its contributors.
