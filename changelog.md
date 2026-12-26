# Changelog

The notable changes in each version of the `OfficeOpenXml` and `OfficeOpenXml.Html` packages. Versions before 1.0.0 can have breaking changes.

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
