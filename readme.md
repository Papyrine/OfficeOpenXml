# OfficeOpenXml

[![Build](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml/badge.svg)](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml)

A .NET library for reading, writing and validating Word, Excel and PowerPoint files (docx, xlsx and pptx). Office is not required.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). It is not maintained or supported by Microsoft.

The API is low level. It has a class for each XML element in the file formats, so using it well takes some knowledge of [how the formats work](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk).


## NuGet package

Everything is in one package, `OfficeOpenXml`. It is not on NuGet yet. The first release will be 1.0.0.

It supports .NET 10 and later, and .NET Framework 4.7.2 and later.


## Usage

The examples use these namespaces:

<!-- snippet: Namespaces -->
<a id='snippet-Namespaces'></a>
```cs
using OfficeOpenXml;
using OfficeOpenXml.Linq;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L3-L11' title='Snippet source file'>snippet source</a> | <a href='#snippet-Namespaces' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Create a Word document

<!-- snippet: CreateDocument -->
<a id='snippet-CreateDocument'></a>
```cs
using var document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
var mainPart = document.AddMainDocumentPart();
mainPart.Document = new Document(
    new Body(
        new Paragraph(
            new Run(
                new Text("Hello")))));
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L44-L54' title='Snippet source file'>snippet source</a> | <a href='#snippet-CreateDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Read a Word document

<!-- snippet: ReadDocument -->
<a id='snippet-ReadDocument'></a>
```cs
using var document = WordprocessingDocument.Open(path, isEditable: false);
var body = document.MainDocumentPart!.Document!.Body!;
foreach (var paragraph in body.Elements<Paragraph>())
{
    Console.WriteLine(paragraph.InnerText);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L59-L68' title='Snippet source file'>snippet source</a> | <a href='#snippet-ReadDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Validate a document

Pass the Office version to check against, because the default is Office 2007.

<!-- snippet: ValidateDocument -->
<a id='snippet-ValidateDocument'></a>
```cs
using var document = WordprocessingDocument.Open(path, isEditable: false);
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
foreach (var error in validator.Validate(document))
{
    Console.WriteLine($"{error.Path?.XPath}: {error.Description}");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L73-L82' title='Snippet source file'>snippet source</a> | <a href='#snippet-ValidateDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Query a document with LINQ to XML

Any part can also be read as an `XDocument`. The element and attribute names are in classes named after the usual namespace prefixes, such as `W` for Word.

<!-- snippet: QueryDocument -->
<a id='snippet-QueryDocument'></a>
```cs
using var document = WordprocessingDocument.Open(path, isEditable: false);
var xml = document.MainDocumentPart!.GetXDocument();
foreach (var text in xml.Descendants(W.t))
{
    Console.WriteLine(text.Value);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L87-L96' title='Snippet source file'>snippet source</a> | <a href='#snippet-QueryDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

For more, see the [samples](samples).


## Moving from the Open XML SDK

1. Replace all of the `DocumentFormat.OpenXml` package references with `OfficeOpenXml`, which also includes the Framework, Features and Linq packages.
1. Replace `DocumentFormat.OpenXml` with `OfficeOpenXml` in the code. The rest of each namespace is the same, and so are the type names. For example, `DocumentFormat.OpenXml.Packaging` is now `OfficeOpenXml.Packaging`.

Check these first:

* .NET 8, .NET 9 and .NET Standard are not supported.
* Other packages that depend on `DocumentFormat.OpenXml` can be used in the same project, but they won't accept objects from this library, such as a `WordprocessingDocument`.
* [EPPlus](https://github.com/EPPlusSoftware/EPPlus) also uses the `OfficeOpenXml` namespace, so some type names could be ambiguous in a project that uses both.

[Differences from Open-XML-SDK](docs/Differences.md) has the full list.


## Documentation

* [Microsoft's Open XML SDK documentation](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk) also applies to this fork, apart from the package names and namespaces. It has how-to guides for [Word](https://learn.microsoft.com/en-us/office/open-xml/word/overview), [Excel](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/overview) and [PowerPoint](https://learn.microsoft.com/en-us/office/open-xml/presentation/overview).
* [Features](docs/Features.md) explains how to extend documents and parts with custom behavior.
* [Diagnostics](docs/Diagnostics.md) lists the warnings for experimental APIs.


## Known issues

* On .NET, parts are held in memory uncompressed while a document is open for editing, so large documents can use a lot of memory. This is a [.NET limitation](https://github.com/dotnet/runtime/issues/1544).
* On .NET Framework, editing a large document can throw an `IsolatedStorageException` when the code runs in an `AppDomain` without enough evidence, such as in some add-ins. There is a [sample with a workaround](samples/IsolatedStorageExceptionWorkaround).


## Building

Requires the [.NET 11 SDK](https://dotnet.microsoft.com/download), and the .NET 10 runtime to run the tests. The .NET Framework tests only run on Windows.

```
dotnet build src
dotnet test --solution src/OfficeOpenXml.slnx
```


## License

[MIT](LICENSE). Most of the code comes from the Open XML SDK, by Microsoft and its contributors.
