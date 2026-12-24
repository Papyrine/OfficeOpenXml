# Differences from Open-XML-SDK

How this fork differs from [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK).

Last compared on 2026-12-24, against upstream commit [`431ab05c`](https://github.com/dotnet/Open-XML-SDK/commit/431ab05cf160248cc3885a4a766026d4f8243792) (40 commits after v3.5.1).

**What ships is one package and assembly instead of four, with its own name, version and supported frameworks, and one bug fix.** The rest of the changes are to code style, CI, tests, samples and build-time dependencies.

## Packages and assemblies

This fork will be published as one new package, `OfficeOpenXml`, starting at 1.0.0. It has one assembly, also named `OfficeOpenXml`, which contains everything from upstream's four:

- DocumentFormat.OpenXml
- DocumentFormat.OpenXml.Framework
- DocumentFormat.OpenXml.Features
- DocumentFormat.OpenXml.Linq

Both can be loaded in the same app, for example when a library depends on upstream's package. A project that can see both gets compile errors (CS0433) when it uses their types, because the namespaces are the same. To avoid that, reference upstream's `DocumentFormat.OpenXml` and `DocumentFormat.OpenXml.Framework` packages directly in that project with `ExcludeAssets="compile"`.

The debugging symbols are inside the assembly. Upstream publishes them separately, as `.snupkg` packages.

## Bug fixes

- Validating on several threads could report errors that aren't there, such as a duplicate attribute value (`Sem_UniqueAttributeValue`). It happened when two threads were the first to use an element type at the same moment. The fix is in `ElementMetadataFactoryFeature`.

## Performance

No difference expected, and not benchmarked. Dropping frameworks only removed code that net10.0 and .NET Framework 4.7.2 apps never ran, combining the assemblies only moved code, and the code style changes don't change what the code does. The net472 code does differ slightly: upstream compiles .NET Framework with `peverify-compat`, which makes the compiler copy some structs held in read-only fields before using them, and this fork doesn't.

## Namespaces

No changes. The types are still in the `DocumentFormat.OpenXml` namespaces.

## Added APIs

None.

## Removed APIs

None on the frameworks that are still supported. The net10.0 assembly has the same public API as upstream's four net10.0 assemblies together. The net472 assembly has the same public API as upstream's four net46 assemblies, which are the ones net472 apps get from upstream.

## Supported frameworks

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

Release build sizes in KB, built with the same settings and without debugging symbols. The net472 column compares with upstream's net46 build.

| Assembly | net472 | net10.0 |
|---|--:|--:|
| **This fork: OfficeOpenXml** | **8,481** | **8,481** |
| Upstream: all four | 8,698 | 8,577 |
| DocumentFormat.OpenXml | 7,894 | 7,786 |
| DocumentFormat.OpenXml.Framework | 455 | 455 |
| DocumentFormat.OpenXml.Features | 27 | 21 |
| DocumentFormat.OpenXml.Linq | 322 | 316 |

The assembly in the package also contains its symbols, which makes it about 11,020 KB on both frameworks. Apps published with native AOT don't include them.

Not using `peverify-compat` accounts for 108 KB of the net472 difference.

An app that only used upstream's main package, which brings in Framework, gets about 130 KB more on net472 and 240 KB more on net10.0.

## Source and build

These don't affect the package, but matter when merging from upstream:

- Test projects are in `src` instead of `test`, and so is the solution.
- Tests use TUnit instead of xunit, so upstream's new tests need converting.
- About 200 library files were changed to match the [ProjectDefaults](https://github.com/SimonCropp/ProjectDefaults) code style, so expect more merge conflicts.
- Building needs the .NET 11 SDK.
