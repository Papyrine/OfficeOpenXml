# Differences from Open-XML-SDK

How this fork differs from [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK).

Last compared on 2026-12-24, against upstream commit [`431ab05c`](https://github.com/dotnet/Open-XML-SDK/commit/431ab05cf160248cc3885a4a766026d4f8243792) (40 commits after v3.5.1).

**What ships is one package and assembly instead of four, with its own name, namespaces, version and supported frameworks, and some bug fixes.** The rest of the changes are to code style, CI, tests, samples and build-time dependencies.

## Packages and assemblies

This fork will be published as one new package, `OfficeOpenXml`, starting at 1.0.0. It has one assembly, also named `OfficeOpenXml`, which contains everything from upstream's four:

- DocumentFormat.OpenXml
- DocumentFormat.OpenXml.Framework
- DocumentFormat.OpenXml.Features
- DocumentFormat.OpenXml.Linq

Both can be used in the same project, for example when a library depends on upstream's package. Their types aren't interchangeable: a `WordprocessingDocument` from one can't be passed to code that expects the other's.

The debugging symbols are inside the assembly. Upstream publishes them separately, as `.snupkg` packages.

## Bug fixes

These are all still in upstream:

- Validating on several threads could report errors that aren't there, such as a duplicate attribute value (`Sem_UniqueAttributeValue`). It happened when two threads were the first to use an element type at the same moment. The fix is in `ElementMetadataFactoryFeature`.
- Validating a document that refers to a header, footer, image or other part with a relationship ID that doesn't exist threw a `NullReferenceException`. It now reports `Sem_InvalidRelationshipId`. The fix is in `RelationshipTypeConstraint`.
- `DeletePartsRecursivelyOfType` crashed the process with a stack overflow when parts refer to each other, as slide masters and slide layouts do. The fix is in `OpenXmlPartContainer`.
- Reloading a package failed on .NET Framework after parts had been removed from it, because a dictionary was changed while it was being read. The fix is in `PackageFeatureBase`.
- `Sem_AttributeMutualExclusive` errors contained the name of an internal class where the attribute names should be. The fix is in `AttributeMutualExclusive`.
- `HexBinaryValue.TryGetBytes` and `TryWriteBytes` accepted text with a space in it, which isn't valid hexadecimal. They now return false.
- Text next to child elements was written without escaping it, so `&` and `<` gave invalid XML. In elements the library doesn't know, CDATA text was read with its `<![CDATA[` and `]]>`. The fixes are in `OpenXmlMiscNode` and `OpenXmlUnknownElement`.
- References by index, such as the `BorderId` of a cell format, were compared with the number of all elements in the part, so many that were out of range weren't reported. They now report `Sem_MissingIndexedElement`. The fix is in `IndexReferenceConstraint`.
- Four of those rules, for the value metadata of cells and for cells in the revision log, counted the wrong elements. They are corrected in the generator, in `SchematronCorrections`.
- Range checks and comparisons of attributes ignored numbers with a minus sign or an exponent, so a chart margin of -1 wasn't reported. The fix is in `SemanticConstraint`.
- Two errors about the length of a value didn't say which attribute or element they were about. The fix is in `StringValidator`.

Because of these, a document can get validation errors here that upstream doesn't report.

## Performance

No difference expected, and not benchmarked. Dropping frameworks only removed code that net10.0 and .NET Framework 4.7.2 apps never ran, combining the assemblies only moved code, and the code style changes don't change what the code does. Two things make the compiled net472 code slightly different:

- Upstream compiles .NET Framework with `peverify-compat`, which makes the compiler copy some structs held in read-only fields before using them. This fork doesn't.
- Upstream has its own versions of newer .NET APIs for .NET Framework. This fork uses the ones from [Polyfill](https://github.com/SimonCropp/Polyfill).

## Namespaces

`DocumentFormat.OpenXml` is now `OfficeOpenXml`, in every namespace that starts with it. For example, `DocumentFormat.OpenXml.Wordprocessing` is now `OfficeOpenXml.Wordprocessing`. The rest of each namespace is the same, and so are the type names.

[EPPlus](https://github.com/EPPlusSoftware/EPPlus) also uses the `OfficeOpenXml` namespace, so some type names could be ambiguous in a project that uses both.

## Added APIs

None.

## Removed APIs

None on the frameworks that are still supported. Apart from the namespaces, the net10.0 assembly has the same public API as upstream's four net10.0 assemblies together. The net472 assembly has the same public API as upstream's four net46 assemblies, which are the ones net472 apps get from upstream.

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
| **This fork: OfficeOpenXml** | **7,893** | **7,893** |
| Upstream: all four | 8,698 | 8,577 |
| DocumentFormat.OpenXml | 7,894 | 7,786 |
| DocumentFormat.OpenXml.Framework | 455 | 455 |
| DocumentFormat.OpenXml.Features | 27 | 21 |
| DocumentFormat.OpenXml.Linq | 322 | 316 |

The assembly in the package also contains its symbols, which makes it 10,433 KB on net472 and 10,428 KB on net10.0. Apps published with native AOT don't include them.

[Squash](https://github.com/SimonCropp/Squash) makes it smaller, by trimming internal code that nothing uses, such as most of Polyfill. Without it, the assembly would be 8,712 KB on net472 and 8,589 KB on net10.0.

It is also smaller than upstream's main package with Framework, which that package brings in: by 456 KB on net472 and 348 KB on net10.0.

## Source and build

These don't affect the package, but matter when merging from upstream:

- Upstream's four library projects are combined in `src/OfficeOpenXml`. The test projects from `test`, the generator projects from `gen` and the solution are in `src` too.
- Nearly every library file differs, because of the namespaces and the [ProjectDefaults](https://github.com/SimonCropp/ProjectDefaults) code style, so expect merge conflicts. The style leaves out `private` and `internal` where they are the default, and any `using` that isn't needed. It uses collection expressions, such as `[1, 2]`.
- Internal types aren't in a namespace. Two were renamed because their names were then used twice: the `ElementState` struct is `ElementMetadataState`, and the validation `OpenXmlElementExtensionMethods` is `OpenXmlElementMCExtensionMethods`.
- `data/` is the same as upstream's, so it still has their namespaces. The generator changes them as it reads the files, and corrects the wrong rules.
- Upstream's own versions of newer .NET APIs, in `src/common`, are replaced by Polyfill.
- Tests use TUnit instead of xunit, so upstream's new tests need converting. Many of them compare with [Verify](https://github.com/VerifyTests/Verify) snapshots.
- Building needs the .NET 11 SDK.
