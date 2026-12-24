# Differences from Open-XML-SDK

How this fork differs from [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK).

Last compared on 2026-12-24, against upstream commit [`431ab05c`](https://github.com/dotnet/Open-XML-SDK/commit/431ab05cf160248cc3885a4a766026d4f8243792) (40 commits after v3.5.1).

**What ships differs in package and assembly names, version, and supported frameworks.** The rest of the changes are to CI, tests, samples and build-time dependencies.

## Packages and assemblies

This fork will be published as new packages, starting at 1.0.0. Each assembly has the same name as its package.

| Upstream | This fork |
|---|---|
| DocumentFormat.OpenXml | OfficeOpenXml |
| DocumentFormat.OpenXml.Framework | OfficeOpenXml.Framework |
| DocumentFormat.OpenXml.Features | OfficeOpenXml.Features |
| DocumentFormat.OpenXml.Linq | OfficeOpenXml.Linq |

Both can be loaded in the same app, for example when a library depends on upstream's package. A project that can see both gets compile errors (CS0433) when it uses their types, because the namespaces are the same. To avoid that, reference upstream's `DocumentFormat.OpenXml` and `DocumentFormat.OpenXml.Framework` packages directly in that project with `ExcludeAssets="compile"`.

## Performance

No difference expected, and not benchmarked. Dropping frameworks only removed code that net10.0 and .NET Framework 4.7.2 apps never ran.

## Namespaces

No changes. The types are still in the `DocumentFormat.OpenXml` namespaces.

## Added APIs

None.

## Removed APIs

None on the frameworks that are still supported. The net10.0 build has the same public API as upstream's net10.0 build, and the net472 build has the same public API as upstream's net46 build, which is the one net472 apps get from upstream.

## Supported frameworks

All four packages support the same frameworks.

| | Frameworks |
|---|---|
| This fork | net472, net10.0 |
| Upstream | net35, net40, net46, netstandard2.0, net8.0, net10.0 (Framework also has net6.0) |

These can use upstream's packages but not this fork's:

- .NET Framework apps older than 4.7.2
- .NET apps older than .NET 10, including .NET 8 and 9
- Libraries that target .NET Standard

.NET versions after 10 use the net10.0 build.

## Assembly sizes

Release build sizes in KB, built with the same settings. The net472 column compares with upstream's net46 build.

| Assembly | net472 upstream | net472 fork | net10.0 upstream | net10.0 fork |
|---|--:|--:|--:|--:|
| OfficeOpenXml | 7,894 | 7,894 | 7,786 | 7,786 |
| OfficeOpenXml.Framework | 455 | 455 | 455 | 455 |
| OfficeOpenXml.Features | 27 | 27 | 21 | 21 |
| OfficeOpenXml.Linq | 322 | 322 | 316 | 316 |
