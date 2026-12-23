# Differences from Open-XML-SDK

How this fork differs from [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK).

Last compared on 2026-12-24, against upstream commit [`431ab05c`](https://github.com/dotnet/Open-XML-SDK/commit/431ab05cf160248cc3885a4a766026d4f8243792) (40 commits after v3.5.1).

**There are no differences in what ships yet.** Only CI, test, sample and build-time dependency files have changed. Built with the same settings, every assembly is byte-for-byte identical to upstream's.

## Performance

No difference.

## Namespaces

No changes. Namespaces, assemblies and packages all keep their `DocumentFormat.OpenXml` names.

## Added APIs

None.

## Removed APIs

None.

## Supported frameworks

No changes.

| Assembly | Frameworks |
|---|---|
| DocumentFormat.OpenXml | net35, net40, net46, netstandard2.0, net8.0, net10.0 |
| DocumentFormat.OpenXml.Framework | net35, net40, net46, netstandard2.0, net6.0, net8.0, net10.0 |
| DocumentFormat.OpenXml.Features | net35, net40, net46, netstandard2.0, net8.0, net10.0 |
| DocumentFormat.OpenXml.Linq | net35, net40, net46, netstandard2.0, net8.0, net10.0 |

## Assembly sizes

No difference. Release build sizes in KB, the same for both:

| Assembly | net35 | net40 | net46 | netstandard2.0 | net6.0 | net8.0 | net10.0 |
|---|--:|--:|--:|--:|--:|--:|--:|
| DocumentFormat.OpenXml | 7,892 | 7,894 | 7,894 | 7,787 | - | 7,786 | 7,786 |
| DocumentFormat.OpenXml.Framework | 456 | 454 | 455 | 459 | 456 | 455 | 455 |
| DocumentFormat.OpenXml.Features | 31 | 29 | 27 | 27 | - | 21 | 21 |
| DocumentFormat.OpenXml.Linq | 326 | 324 | 322 | 322 | - | 316 | 316 |
