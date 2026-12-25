# OfficeOpenXml

[![Build](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml/badge.svg)](https://github.com/Papyrine/OfficeOpenXml/actions/workflows/build.yml)
[![NuGet Status](https://img.shields.io/nuget/v/OfficeOpenXml.svg)](https://www.nuget.org/packages/OfficeOpenXml/)

A .NET library for reading, writing and validating Word, Excel and PowerPoint files (docx, xlsx and pptx). Office is not required.

This is a fork of Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK). It is not maintained or supported by Microsoft.

Most of the API is low level. It has a class for each XML element in the file formats, so using it well takes some knowledge of [how the formats work](https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk). On top of that, there are two APIs that the Open XML SDK doesn't have:

* [`OfficeOpenXml.Word`](docs/Word.md) builds and reads Word documents, and takes care of the details that are easy to get wrong.
* [`OfficeOpenXml.Streaming`](docs/Streaming.md) writes Word, Excel and PowerPoint files to streams that can't seek, such as HTTP responses. It needs .NET 10 or later.


## NuGet package

Everything is in one package, [`OfficeOpenXml`](https://www.nuget.org/packages/OfficeOpenXml/). The first release is 0.1.0, and versions before 1.0.0 can have breaking changes.

It supports .NET 10 and later, and .NET Framework 4.7.2 and later.


## Usage

The examples use these namespaces, apart from the one for `OfficeOpenXml.Word`:

<!-- snippet: Namespaces -->
<a id='snippet-Namespaces'></a>
```cs
using OfficeOpenXml.Linq;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L5-L11' title='Snippet source file'>snippet source</a> | <a href='#snippet-Namespaces' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Create a Word document

<!-- snippet: CreateDocument -->
<a id='snippet-CreateDocument'></a>
```cs
using var document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
var mainPart = document.AddMainDocumentPart();
mainPart.Document = new(
    new Body(
        new Paragraph(
            new Run(
                new Text("Hello")))));
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L45-L55' title='Snippet source file'>snippet source</a> | <a href='#snippet-CreateDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Create a Word document with `OfficeOpenXml.Word`

This API has its own `Document`, `Table` and other types, so import `OfficeOpenXml.Word` instead of `OfficeOpenXml.Wordprocessing`. To use both in one project, [turn on the aliases](docs/Word.md#name-collisions).

<!-- snippet: NestedBuilder -->
<a id='snippet-NestedBuilder'></a>
```cs
using var document = Document.Create();

document.Body.AddTable(
    _ => _
        .Style("TableGrid")
        .Width(Width.Percent(100))
        .Row(
            row => row
                .Cell(Width.Percent(22), _ => _.AddParagraph(_ => _.Bold("Source")))
                .Cell(Width.Percent(78), "Budget paper 2")));

var bytes = document.ToArray();
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L14-L29' title='Snippet source file'>snippet source</a> | <a href='#snippet-NestedBuilder' title='Start of snippet'>anchor</a></sup>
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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L60-L69' title='Snippet source file'>snippet source</a> | <a href='#snippet-ReadDocument' title='Start of snippet'>anchor</a></sup>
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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L74-L83' title='Snippet source file'>snippet source</a> | <a href='#snippet-ValidateDocument' title='Start of snippet'>anchor</a></sup>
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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L88-L97' title='Snippet source file'>snippet source</a> | <a href='#snippet-QueryDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

For more, see the [samples](docs/Samples.md).


## Moving from OpenXmlKit

[OpenXmlKit](https://github.com/Papyrine/OpenXmlKit) is part of this library now. Most of the upgrade is replacing package references and namespaces. [Upgrading from OpenXmlKit](docs/UpgradeFromOpenXmlKit.md) has the steps, and what else to check.


## Moving from OpenXmlHtml

[OpenXmlHtml](https://github.com/Papyrine/OpenXmlHtml) is now the `OfficeOpenXml.Html` package. [Upgrading from OpenXmlHtml](docs/UpgradeFromOpenXmlHtml.md) has the steps, and what else to check.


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
* [Word documents](docs/Word.md) covers building and reading with `OfficeOpenXml.Word`.
* [Streaming](docs/Streaming.md) covers writing files with `OfficeOpenXml.Streaming`.
* [Samples](docs/Samples.md) has threaded comments, SVG images, document tasks and more.
* [HTML](docs/Html.md) covers converting HTML to Word and Excel content, with the `OfficeOpenXml.Html` package.
* [Features](docs/Features.md) explains how to extend documents and parts with custom behavior.
* [Diagnostics](docs/Diagnostics.md) lists the warnings for experimental APIs.


## Known issues

* On .NET, parts are held in memory uncompressed while a document is open for editing, so large documents can use a lot of memory. This is a [.NET limitation](https://github.com/dotnet/runtime/issues/1544).
* On .NET Framework, editing a large document can throw an `IsolatedStorageException` when the code runs in an `AppDomain` without enough evidence, such as in some add-ins. There is a [workaround](docs/IsolatedStorage.md).


## Building

Requires the [.NET 11 SDK](https://dotnet.microsoft.com/download). The .NET Framework tests only run on Windows.

```
dotnet build src
dotnet test --solution src/OfficeOpenXml.slnx
```


## License

[MIT](LICENSE). Most of the code comes from the Open XML SDK, by Microsoft and its contributors. `OfficeOpenXml.Word` and `OfficeOpenXml.Streaming` come from OpenXmlKit, by Brandt Vavasour and Simon Cropp.
