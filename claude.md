# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A fork of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK) (the `upstream` remote): strongly-typed .NET classes for reading, writing and validating Word, Excel and PowerPoint files.

It ships as one package and assembly, `OfficeOpenXml`, built from `src/DocumentFormat.OpenXml`. The `DocumentFormat.OpenXml` namespaces are kept for now, and so are the project and folder names, to keep merges from upstream simple.

## Differences from upstream

[docs/Differences.md](docs/Differences.md) tracks how this fork differs from Open-XML-SDK: performance, namespaces, added and removed APIs, supported frameworks and assembly sizes.

Update it in the same change whenever any of those change, and after merging from upstream. Performance and size entries need measured numbers for both sides, built with the same settings.

## Build & Test Commands

Run from the repository root.

```bash
dotnet build --configuration Release
dotnet test --configuration Release

# One project on one framework
dotnet test --project test/DocumentFormat.OpenXml.Tests -c Release -f net10.0

# One test method, or one class
dotnet test --project test/DocumentFormat.OpenXml.Tests -c Release -f net10.0 --filter-method "*SinglePartMalformedRoundtrips"
dotnet test --project test/DocumentFormat.OpenXml.Tests -c Release -f net10.0 --filter-class "*PackageUriHandlingTests"

# Benchmarks matching a filter
dotnet run --project test/DocumentFormat.OpenXml.Benchmarks -c Release -f net10.0 -- --filter "*CloneNode*"
```

- Tests are xunit v3 on Microsoft.Testing.Platform, so narrow with `--filter-method` or `--filter-class`, not VSTest's `--filter`.
- Tests run on net10.0, plus net472 on Windows. Packages that .NET already includes must only be referenced for net472, or restore fails on Ubuntu (NU1510) but not on Windows. To check locally, restore a separate copy with `-p:TestTargetFrameworks=net10.0 -p:Configuration=Release`.
- Only Release treats warnings as errors. That includes StyleCop, the API analyzers and NuGet vulnerability warnings, so a newly reported vulnerable package fails restore.
- All build output goes to `artifacts/`.

## Architecture

### Most of the code is generated

The element and part classes come from a Roslyn source generator, not from files in `src`:

1. `data/` holds JSON describing the schemas, parts, namespaces and schematron rules. Its readme says it is produced by a separate Microsoft back end and shouldn't be edited by hand.
2. `gen/DocumentFormat.OpenXml.Generator` is the source generator. The models and code writers it uses are in `gen/DocumentFormat.OpenXml.Generator.Models`.
3. `DocumentFormat_OpenXml_Generator_*` properties in the csproj pick what to generate.
4. `generated/` is a copy of the output, written when `src/DocumentFormat.OpenXml` builds. It is not compiled, but it is committed so changes can be reviewed.

Never edit `generated/`. After changing `gen/` or `data/`, build and commit the updated files: CI deletes them, rebuilds and fails if anything differs. To add members to a generated class, write a partial class under `src/DocumentFormat.OpenXml/Schema` or `Packaging` (`TableRow.cs` is a small example).

### Where upstream's four projects went

Upstream has separate Framework, Features and Linq projects. They are all in `src/DocumentFormat.OpenXml` here:

- **Framework**: same relative paths, so `src/DocumentFormat.OpenXml.Framework/Packaging` is now in `src/DocumentFormat.OpenXml/Packaging`. This is everything not tied to a schema, including `OpenXmlElement`, readers and writers, simple types, features and validation.
- **Features**: `Features/ElementEvents`, `Features/ParagraphId` and `Features/RandomNumberGenerator`.
- **Linq**: `Linq/`, along with the generated `XName` constants.

Their tests, and `Packaging.Tests`, are in the `Framework`, `Features`, `Linq` and `Packaging` folders of `test/DocumentFormat.OpenXml.Tests`. Those files need `#nullable enable` at the top, because that project has it off.

When merging from upstream, check that new files in the old folders end up in the new ones.

### Element metadata

Each generated element overrides `ConfigureMetadata`, which declares its schema type, attributes, allowed children, particle (child order and occurrence) and validators. `ElementMetadataFactoryFeature` builds this once per type and caches it. Parsing, typed child properties, attribute access and validation all read from it, so there is no per-element parsing code.

### Features

Behavior and state hang off `IFeatureCollection`, modelled on ASP.NET Core's request features ([docs/Features.md](docs/Features.md)). Lookups fall through from element to part to package to the shared defaults. Reach for an existing feature before adding a field to `OpenXmlPackage` or `OpenXmlPart`.

Opening a document runs a middleware-style pipeline of `Use(...)` steps that set these features up. The default pipeline is `UseDefaultBehaviorAndLockBuilder` in `Builder/OpenXmlPackageBuilderExtensions.cs`.

### Validation

`OpenXmlValidator` checks the package structure, then walks each part's elements twice: once against the schema particles, once against the semantic constraints generated from the schematron rules. Results depend on the `FileFormatVersions` passed in.

## Constraints

- The library targets net472 and net10.0, set in `Directory.Build.props`. For code that differs between them, use `#if NET` or `#if NETFRAMEWORK`.
- Polyfills are in `src/common`. The generator uses some of them too, and it has to stay on netstandard2.0 because the compiler loads it.
- Public API changes must be recorded in `src/DocumentFormat.OpenXml/PublicAPI/PublicAPI.Unshipped.txt`, or in `PublicAPI/net10.0` if they are only on net10.0. The schema classes and LINQ names are not tracked: `.globalconfig` in that project lists the namespaces to skip, so a new schema namespace has to be added there.
- This will ship as a new package starting at 1.0.0, so nothing checks it for breaking changes against upstream's packages. Once 1.0.0 is published, set `PackageValidationBaselineVersion` in `src/Directory.Build.targets`.
- CI gets the version from `next-version` in `GitVersion.yml`. Don't push upstream's tags to `origin`: GitVersion would pick up `v3.5.1` instead.
- Schema changes also affect the expected data in `ElementChildren.json`, `Particles.json` and `PartConstraintData.json` under `test/`.
- Experimental APIs are marked with `OOXML000x` diagnostics ([docs/Diagnostics.md](docs/Diagnostics.md)).

## CI

- Upstream's signing, NuGet release, code coverage and agentic workflows are removed, and Dependabot is paused in `.github/dependabot.yml`.
- Build tests Release on Windows (net472 and net10.0) and Ubuntu (net10.0), plus one Debug job on Windows because the library's assertions only run in Debug. The Ubuntu job also checks `generated/`.
- Benchmarks only run when started by hand: `gh workflow run benchmarks.yml`.
- Pushes that only touch `docs/` or markdown files don't start a run.
- The AOT workflow sets `SamplesPublishAot`, not `PublishAot`, because the netstandard2.0 generator projects can't be AOT compiled.
