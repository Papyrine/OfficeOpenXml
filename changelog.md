# Changelog

The notable changes in each version of the `OfficeOpenXml` and `OfficeOpenXml.Html` packages. Versions before 1.0.0 can have breaking changes.

## 0.4.0

- Using anything in `OfficeOpenXml.Linq.P188`, the names of the elements of modern PowerPoint comments, no longer throws a `TypeInitializationException`.
- Copying a null `Base64BinaryValue` with `new Base64BinaryValue(source)` now throws, as the other simple types do. It gave an empty value before.
- A parameter that isn't marked as nullable is no longer checked for null. The compiler already warns about passing null to it when nullable is enabled, so enable that. Without it, null usually causes a `NullReferenceException` where it was an `ArgumentNullException`, or an `InvalidOperationException` when a null simple type such as `BooleanValue` is converted to its value. It can also go unnoticed until later.
- Some parameters that already accepted null are now also marked as nullable, such as the attributes of `OpenXmlWriter.WriteStartElement` and the namespace of `OpenXmlElement.GetAttribute`. What they do with null is the same. A class that overrides one of these methods gets a nullable warning until its parameters are marked as nullable too.
- The compiler now only warns that the result of `RemoveChild` can be null when the child to remove can be. It always did before. `ReplaceChild` on an `OpenXmlElement` never got that warning, and now gets it when the child to replace can be null.
- `OpenXmlAttribute`, `IdPartPair` and `FeatureEventArgs` are now records, and so are `Color`, `Length`, `Toggle` and `Width` in `OfficeOpenXml.Word`. They compare the same as before. `ToString` of the first three now shows what is in them, such as `w:val="1"` for an attribute. It was the name of the type before.
- On .NET Framework, `OfficeOpenXml` now depends on the `Microsoft.Bcl.HashCode` package. It had no dependencies there before.
- `OfficeOpenXml.Html` has no changes of its own.

## 0.3.0

- Reading, creating, changing and validating documents takes less time and memory. Compared with `DocumentFormat.OpenXml` 3.5.1, reading a document took 42% to 76% less time and 16% to 58% less memory, creating one 15% to 24% less time, and validating one 29% less time. Changing a document and saving it took 23% to 61% less time, except that adding a slide to a presentation took the same.
- A document that is opened for reading is no longer copied to a temporary file first. Its file now stays open until the document is closed, so Windows doesn't let anything else write to the file, move it or delete it meanwhile. A stream that the document was opened on has to stay open and unchanged that long.
- `Append` has an overload for one element, which creates no array. `Append(null)` no longer compiles. It did nothing, so remove the call, or cast `null` to `OpenXmlElement`.
- `ChildElements[i]` reads from an array of the children, so a loop over them by index no longer gets slower with every child.
- `CreateFromTemplate` closes the template once it is copied.
- The constructor of `ValidationErrorInfo` is now internal. Only the library can set its properties, so an instance made elsewhere was always empty.
- `OfficeOpenXml.Html` has no changes of its own.

The measurements: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Differences.md#measurements

## 0.2.0

- New package `OfficeOpenXml.Html`, which converts HTML to Word and Excel content. It was the OpenXmlHtml package. It needs .NET 10 or later, and always has the same version as `OfficeOpenXml`.
- `OfficeOpenXml` has an assembly for .NET 11, built from the same code as the one for .NET 10.

Moving from OpenXmlHtml: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/UpgradeFromOpenXmlHtml.md

## 0.1.0

The first release. This is a fork of Microsoft's Open XML SDK, taken 40 commits after its version 3.5.1. Compared with that:

- One package and one assembly, `OfficeOpenXml`, replace `DocumentFormat.OpenXml`, `DocumentFormat.OpenXml.Framework`, `DocumentFormat.OpenXml.Features` and `DocumentFormat.OpenXml.Linq`.
- `DocumentFormat.OpenXml` is now `OfficeOpenXml` in every namespace. The type names are the same.
- `OfficeOpenXml.Word` builds and reads Word documents.
- `OfficeOpenXml.Streaming` writes Word, Excel and PowerPoint files to streams that can't seek. It needs .NET 10 or later.
- Saving only writes the parts that were changed, and the other parts keep their exact content.
- It has bug fixes that the Open XML SDK doesn't have.
- It supports .NET 10 and later, and .NET Framework 4.7.2 and later.

All the differences, with their commits: https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Differences.md

The changes before the fork: https://github.com/dotnet/Open-XML-SDK/blob/main/CHANGELOG.md
