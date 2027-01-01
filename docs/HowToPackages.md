# Opening files and working with parts

What Word, Excel and PowerPoint files have in common. The examples use a Word document, but `SpreadsheetDocument` and `PresentationDocument` work the same way. For what is in each of them, see the guides for [Word](HowToWord.md), [Excel](HowToExcel.md) and [PowerPoint](HowToPowerPoint.md).

This guide is based on [Microsoft's documentation](https://learn.microsoft.com/en-us/office/open-xml/general/overview) of the Open XML SDK, from [OfficeDev/open-xml-docs](https://github.com/OfficeDev/open-xml-docs). The text is new, and the code is adapted to this library and tested with it.


## How a file is structured

A `.docx`, `.xlsx` or `.pptx` file is a zip file, which is called a package. The files in it are parts. Most of them are XML, and the rest are images, fonts and the like.

A part is found through a relationship, not by its path. Each relationship has an ID, and belongs to the package or to another part. The text of a Word document, for example, only has the ID of an image, and the relationship with that ID leads to the image itself. So there are always two things to do: add or delete a part, and add or remove what refers to it in the XML.

In this library:

| | |
|---|---|
| The package | `WordprocessingDocument`, `SpreadsheetDocument` or `PresentationDocument` |
| A part | A class such as `MainDocumentPart`, `WorksheetPart` or `SlidePart` |
| The XML of a part | The root element of the part, such as `MainDocumentPart.Document`. It is read when it is first used |
| The ID of a relationship | `GetIdOfPart` and `GetPartById` on the part that refers to the other one |


## Create a document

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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L36-L46' title='Snippet source file'>snippet source</a> | <a href='#snippet-CreateDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Open a document for reading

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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L51-L60' title='Snippet source file'>snippet source</a> | <a href='#snippet-ReadDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `isEditable: false`, nothing is saved, so the file or stream can be read-only.


## Edit a document in a stream

<!-- snippet: PackageEditStream -->
<a id='snippet-PackageEditStream'></a>
```cs
static void AddParagraph(Stream stream, string text)
{
    using var document = WordprocessingDocument.Open(stream, isEditable: true);
    var body = document.MainDocumentPart!.Document!.Body!;

    // The properties of the last section have to stay at the end of the body
    body.InsertBefore(
        new Paragraph(new Run(new Text(text))),
        body.GetFirstChild<SectionProperties>());
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L13-L26' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageEditStream' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Closing the document writes the changes to the stream, and leaves the stream open.

The stream has to be able to seek and to grow. `new MemoryStream(bytes)` can't grow, so create an empty one and copy the bytes into it. To write to a stream that can't seek, such as an HTTP response, see [Streaming](Streaming.md).


## Save only when everything worked

Closing a document saves it, also when it is closed because of an exception. Turn `AutoSave` off to decide that in the code:

<!-- snippet: PackageManualSave -->
<a id='snippet-PackageManualSave'></a>
```cs
var settings = new OpenSettings
{
    AutoSave = false
};
using var document = WordprocessingDocument.Open(path, isEditable: true, settings);

var paragraph = document.MainDocumentPart!.Document!.Body!.GetFirstChild<Paragraph>()!;
paragraph.AppendChild(new Run(new Text("Changed")));

// Without this, closing the document drops the change
if (isConfirmed)
{
    document.Save();
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L57-L74' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageManualSave' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Start from a template

`Clone` copies a document that is already open to another file or stream, and opens the copy. The original isn't changed:

<!-- snippet: PackageCopy -->
<a id='snippet-PackageCopy'></a>
```cs
using (var copy = template.Clone(target, isEditable: true))
{
    copy.PackageProperties.Title = "The copy";
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L91-L98' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageCopy' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## List the parts

<!-- snippet: PackageListParts -->
<a id='snippet-PackageListParts'></a>
```cs
foreach (var part in document.GetAllParts())
{
    Console.WriteLine($"{part.Uri} {part.ContentType}");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L111-L118' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageListParts' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Read a part as text

Any part can be read as a stream, including parts that the library has no class for:

<!-- snippet: PackageReadPart -->
<a id='snippet-PackageReadPart'></a>
```cs
static string ReadXml(OpenXmlPart part)
{
    using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
    using var reader = new StreamReader(stream);
    return reader.ReadToEnd();
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L123-L132' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageReadPart' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

To write a part, pass a stream to `FeedData`. When the root element of that part was already used, don't change both, because saving the element replaces what was written.


## Add a part

<!-- snippet: PackageAddPart -->
<a id='snippet-PackageAddPart'></a>
```cs
static string AddCustomXml(MainDocumentPart mainPart, Stream xml)
{
    var part = mainPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);
    part.FeedData(xml);

    // The id of the relationship, which is how the main part finds the new one
    return mainPart.GetIdOfPart(part);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L143-L154' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageAddPart' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`AddNewPart<T>` creates any kind of part, and some kinds have a method of their own, such as `AddImagePart`. Which parts another part can have is checked: `AddNewPart<WorksheetPart>` on a `MainDocumentPart` throws.


## Copy a part from another document

<!-- snippet: PackageCopyPart -->
<a id='snippet-PackageCopyPart'></a>
```cs
static void CopyTheme(WordprocessingDocument source, WordprocessingDocument target)
{
    var targetPart = target.MainDocumentPart!;
    if (targetPart.ThemePart is { } oldTheme)
    {
        targetPart.DeletePart(oldTheme);
    }

    // This also copies the parts that the theme refers to, such as its images
    targetPart.AddPart(source.MainDocumentPart!.ThemePart!);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L170-L184' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageCopyPart' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`AddPart` with a part of another document copies it. With a part of the same document, it only adds a relationship, and both use the same part.


## Delete a part

<!-- snippet: PackageRemovePart -->
<a id='snippet-PackageRemovePart'></a>
```cs
if (mainPart.ThemePart is { } themePart)
{
    mainPart.DeletePart(themePart);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L208-L215' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageRemovePart' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`DeletePart` removes the relationship, and also the part when nothing else refers to it. It doesn't look for the ID in the XML. If something there still has it, as for a header or an image, remove that as well, or Office may report the file as damaged.


## Set the title, author and other properties

<!-- snippet: PackageProperties -->
<a id='snippet-PackageProperties'></a>
```cs
// Title, author, keywords and so on
document.PackageProperties.Title = "Annual report";
document.PackageProperties.Creator = "Jose Contoso";

// What the application adds, such as the company and the number of pages
var part = document.ExtendedFilePropertiesPart ?? document.AddExtendedFilePropertiesPart();
part.Properties ??= new();
part.Properties.Company = new("Contoso");
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L227-L238' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageProperties' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Office calculates the numbers of pages and words when it saves a document. In a document that was created by code, they are missing.


## Set custom properties

These are on the Custom tab of the properties in Word, and a field such as `DOCPROPERTY Client` can show one in the text.

<!-- snippet: PackageCustomProperty -->
<a id='snippet-PackageCustomProperty'></a>
```cs
static void SetCustomProperty(WordprocessingDocument document, string name, OpenXmlElement value)
{
    var part = document.CustomFilePropertiesPart ?? document.AddCustomFilePropertiesPart();
    part.Properties ??= new();

    var existing = part.Properties
        .Elements<CustomDocumentProperty>()
        .FirstOrDefault(_ => string.Equals(_.Name?.Value, name, StringComparison.OrdinalIgnoreCase));
    existing?.Remove();

    // The ids start at 2
    var lastId = part.Properties
        .Elements<CustomDocumentProperty>()
        .Select(_ => _.PropertyId!.Value)
        .DefaultIfEmpty(1)
        .Max();
    part.Properties.AppendChild(
        new CustomDocumentProperty(value)
        {
            // Every custom property has this format id
            FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
            PropertyId = lastId + 1,
            Name = name
        });
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L247-L275' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageCustomProperty' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The type of the value is the type of the property:

<!-- snippet: PackageCustomPropertyUsage -->
<a id='snippet-PackageCustomPropertyUsage'></a>
```cs
SetCustomProperty(document, "Client", new VTLPWSTR("Contoso"));
SetCustomProperty(document, "Version", new VTInt32("3"));
SetCustomProperty(document, "Approved", new VTBool("true"));
SetCustomProperty(document, "Reviewed", new VTFileTime("2027-01-31T00:00:00Z"));
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L283-L290' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageCustomPropertyUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Word keeps the old text of a field until it is updated, for example by selecting it and pressing F9.


## Read content of newer versions of Office

Something that only newer versions of Office understand is often in the file twice: in an `mc:AlternateContent`, with one or more `mc:Choice` elements for the versions that know it, and an `mc:Fallback` for the others. Code that looks for an element can find it in both.

To read the document as one version of Office would, name that version when opening it:

<!-- snippet: PackageMarkupCompatibility -->
<a id='snippet-PackageMarkupCompatibility'></a>
```cs
var settings = new OpenSettings
{
    MarkupCompatibilityProcessSettings = new(
        MarkupCompatibilityProcessMode.ProcessAllParts,
        FileFormatVersions.Office2013)
};
using var document = WordprocessingDocument.Open(path, isEditable: false, settings);
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PackageGuide.cs#L309-L319' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageMarkupCompatibility' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Each `mc:AlternateContent` is then replaced by what Office 2013 would use, and what that version would ignore is removed. Only do this for reading, because saving the document would lose the rest.


## Validate a document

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
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/ReadmeSnippets.cs#L65-L74' title='Snippet source file'>snippet source</a> | <a href='#snippet-ValidateDocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The validator finds elements and attributes that aren't allowed or are in the wrong place, values of the wrong type, and references to something that doesn't exist. It doesn't find everything that Office reports as damaged, so open at least one of the files that your code creates in Office as well.
