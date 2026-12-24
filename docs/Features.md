# Features

Features are a new concept in v2.14 and later that allows for behavior and state to be contained within the document or part. This is accessed via `Features` property  on packages, parts, and elements. Elements inherit part features, and parts inherit package features.

This is inspired by the pattern ASP.NET Core uses to modify behavior of HttpContext: https://learn.microsoft.com/aspnet/core/fundamentals/request-features. This is an implementation of the [strategy pattern](https://refactoring.guru/design-patterns/strategy) that makes it easy to replace behavior on the fly.

As of v3.0, the `IFeatureCollection` includes the ability to enumerate registered features. 

## Visualizing Registered Features

The in-box implementations of the `IFeatureCollection` provide a helpful debug view so you can see what features are available and what their properties/fields are:

![Features Debug View](feature-debug-view.png)

## Current Features

The features that are currently available are described below and at what scope they are available:

### IDisposableFeature

This feature allows for registering actions that need to run when a package or a part is destroyed or disposed:

<!-- snippet: DisposableFeature -->
<a id='snippet-DisposableFeature'></a>
```cs
package.Features.GetRequired<IDisposableFeature>()
    .Register(() => Console.WriteLine("The package was disposed"));

part.Features.GetRequired<IDisposableFeature>()
    .Register(() => Console.WriteLine("The part was removed or closed"));
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L23-L31' title='Snippet source file'>snippet source</a> | <a href='#snippet-DisposableFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Packages and parts will have their own implementations of this feature. Elements will retrieve the feature for their containing part if available.

### IPackageEventsFeature

This feature allows getting event notifications of when a package is changed:

<!-- snippet: PackageEventsFeature -->
<a id='snippet-PackageEventsFeature'></a>
```cs
package.AddPackageEventsFeature();

var feature = package.Features.GetRequired<IPackageEventsFeature>();
feature.Change += _ => Console.WriteLine($"Package: {_.Type}");
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L44-L51' title='Snippet source file'>snippet source</a> | <a href='#snippet-PackageEventsFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

> Note: There may be times when the package is changed but an event is not fired. Not all areas have been identified where it would make sense to raise an event. Please file an issue if you find one.

### IPartEventsFeature

This feature allows getting event notifications of when a part is changed, such as being created or removed. This is a feature that is added to the package:

<!-- snippet: PartEventsFeature -->
<a id='snippet-PartEventsFeature'></a>
```cs
package.AddPartEventsFeature();

var feature = package.Features.GetRequired<IPartEventsFeature>();
feature.Change += _ => Console.WriteLine($"{_.Argument.Uri}: {_.Type}");
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L65-L72' title='Snippet source file'>snippet source</a> | <a href='#snippet-PartEventsFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Generally, assume that there may be a singleton implementation for the events and verify that the part is the correct part.

> Note: There may be times when the part is changed but an event is not fired. Not all areas have been identified where it would make sense to raise an event. Please file an issue if you find one.

### IPartRootEventsFeature

This feature allows getting event notifications of when a part root is being modified/loaded/created/etc. This is a feature that is added to the part level feature:

<!-- snippet: PartRootEventsFeature -->
<a id='snippet-PartRootEventsFeature'></a>
```cs
part.AddPartRootEventsFeature();

var feature = part.Features.GetRequired<IPartRootEventsFeature>();
feature.Change += _ => Console.WriteLine($"{_.Argument.Uri}: {_.Type}");
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L85-L92' title='Snippet source file'>snippet source</a> | <a href='#snippet-PartRootEventsFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Generally, assume that there may be a singleton implementation for the events and verify that the part is the correct part.

> Note: There may be times when the part root is changed but an event is not fired. Not all areas have been identified where it would make sense to raise an event. Please file an issue if you find one.

## Random numbers and paragraph IDs

These features build on top of the ones above.

### IRandomNumberGeneratorFeature
This feature allows for a shared service to generate random numbers and fill an array.

### IParagraphIdGeneratorFeature

This feature allows for population and tracking of elements that contain paragraph ids. By default, this will ensure uniqueness of values and ensure that values that do exist are valid per the constraints of the standard. To use this feature:

<!-- snippet: ParagraphIdFeature -->
<a id='snippet-ParagraphIdFeature'></a>
```cs
document.AddParagraphIdFeature();

var part = document.AddMainDocumentPart();
var body = new Body();
part.Document = new Document(body);

var paragraph = new Paragraph();

// Sets paragraph.ParagraphId to a unique, valid value
body.AddChild(paragraph);
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L104-L117' title='Snippet source file'>snippet source</a> | <a href='#snippet-ParagraphIdFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This feature can also be used to ensure uniqueness among multiple documents with a slight change:

<!-- snippet: SharedParagraphIdFeature -->
<a id='snippet-SharedParagraphIdFeature'></a>
```cs
var shared = document1
    .AddSharedParagraphIdFeature()
    .Add(document2);

var part1 = document1.AddMainDocumentPart();
var body1 = new Body();
part1.Document = new Document(body1);
var paragraph1 = new Paragraph();
body1.AddChild(paragraph1);

var part2 = document2.AddMainDocumentPart();
var body2 = new Body();
part2.Document = new Document(body2);

// The other document already uses this id, so adding the paragraph gives it a new one
var paragraph2 = new Paragraph
{
    ParagraphId = paragraph1.ParagraphId
};
body2.AddChild(paragraph2);
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L128-L151' title='Snippet source file'>snippet source</a> | <a href='#snippet-SharedParagraphIdFeature' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

## LINQ to XML

This feature allows operating on an `OpenXmlPart` by using XLinq features and directly manipulating `XElement` nodes.

<!-- snippet: SetXElement -->
<a id='snippet-SetXElement'></a>
```cs
var element = new XElement(
    W.document,
    new XAttribute(XNamespace.Xmlns + "w", W.w),
    new XElement(
        W.body,
        new XElement(
            W.p,
            new XElement(
                W.r,
                new XElement(W.t, "Hello World!")))));

part.SetXElement(element);
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/FeatureSnippets.cs#L163-L178' title='Snippet source file'>snippet source</a> | <a href='#snippet-SetXElement' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This `XElement` is cached but will be kept in sync with the underlying part if it were to change.
