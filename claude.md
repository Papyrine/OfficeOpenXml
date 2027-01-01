# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A fork of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK) (the `upstream` remote): strongly-typed .NET classes for reading, writing and validating Word, Excel and PowerPoint files.

The library ships as one package and assembly, `OfficeOpenXml`, built from `src/OfficeOpenXml`. The namespaces start with `OfficeOpenXml` too, where upstream's start with `DocumentFormat.OpenXml`.

Two APIs come from the OpenXmlKit library, not from upstream. Read their design notes before changing them:

- `OfficeOpenXml.Word` builds and reads Word documents: [src/OfficeOpenXml/Word/claude.md](src/OfficeOpenXml/Word/claude.md)
- `OfficeOpenXml.Streaming` writes packages to streams that can't seek: [src/OfficeOpenXml/Streaming/claude.md](src/OfficeOpenXml/Streaming/claude.md)

A second package and assembly, `OfficeOpenXml.Html`, converts HTML to Word and Excel content. It is built from `src/OfficeOpenXml.Html` on top of this library, with its own tests and benchmarks, and has the same version. It was the OpenXmlHtml package. Its design notes are in [src/OfficeOpenXml.Html/claude.md](src/OfficeOpenXml.Html/claude.md).

## Differences from upstream

[docs/Differences.md](docs/Differences.md) tracks how this fork differs from Open-XML-SDK: bug fixes, performance, namespaces, added and removed APIs, supported frameworks, and the sizes of the assembly and its documentation file.

Update it in the same change whenever any of those change, and after merging from upstream. Performance and size entries need measured numbers for both sides, built with the same settings.

Every bug fix and performance improvement listed there ends with links to the commits that made it. A commit can't contain its own hash, so add the link in a separate commit right after. Once a hash is in there, don't amend, squash or rebase that commit, because the hash would change.

## Git

For now, work and commit directly on `main`. Don't create feature branches.

## Build & Test Commands

Run from the repository root.

```bash
dotnet build src --configuration Release

# After changing the generator or data/: run it, and replace the files in src/generated
dotnet build src/OfficeOpenXml --configuration Release -p:Regenerate=true
dotnet test --solution src/OfficeOpenXml.slnx --configuration Release

# One project on one framework
dotnet test --project src/OfficeOpenXml.Tests -c Release -f net11.0

# One test method, or one class
dotnet test --project src/OfficeOpenXml.Tests -c Release -f net11.0 --treenode-filter "/*/*/*/SinglePartMalformedRoundtrips*"
dotnet test --project src/OfficeOpenXml.Tests -c Release -f net11.0 --treenode-filter "/*/*/PackageUriHandlingTests/*"

# Benchmarks matching a filter
dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -- --filter "*CloneNode*"

# Common uses of the library, compared with upstream's package
dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -- --filter "*Scenarios*"

# The same on .NET Framework
dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -p:NetFramework=true --artifacts-path <another folder> -- --filter "*Scenarios*"
```

- Tests are TUnit on Microsoft.Testing.Platform, so narrow with `--treenode-filter "/assembly/namespace/class/method"`, not VSTest's `--filter`.
- TUnit assertions only run when awaited. In callbacks that can't be async, such as event handlers, use `SyncAssert`.
- TUnit runs all tests in parallel. Mark tests that change shared state with `[NotInParallel]`.
- Tests aren't in a namespace, so each class needs its own name. The exceptions are `Samples`, which the AOT project and the filter in `docs/Samples.md` use, and `Snippets`. A name such as `Spreadsheet.Cell` needs `using Spreadsheet = OfficeOpenXml.Spreadsheet;`.
- Snapshot tests use [Verify](https://github.com/VerifyTests/Verify). When a change to the output is intended, review the `*.received.*` files and rename them over the `*.verified.*` ones. Both frameworks normally share one verified file, so drop the `.DotNet11_0` or `.Net4_7` part of the received name.
- `IsEqualTo` on a collection compares references. To compare the contents, use `IsEquivalentTo(expected, CollectionOrdering.Matching)`. Without the second argument, the order is ignored.
- Tests write two files in the library, and fail when they were out of date: `buildTransitive/OfficeOpenXml.props` (`AliasPropsTests`) and `Word/SchemaOrder.Table.cs` (`SchemaOrderTests`). Commit the changed file and run the tests again.
- `EveryDocumentTests` opens every test document and reads all of it. Its snapshot lists what couldn't be read, so adding a test document changes it, and so can a change to the schema. It also fails when reading a document changed its file.
- For tests that validate something in several steps, record the results with `ValidationLog` and verify them once at the end.
- `src/OfficeOpenXml.Generator.Tests` covers both generator projects. It runs the generator on the small made-up schema in `SampleData.cs`.
- The benchmarks in `Scenarios` run the same code on this library and on the `DocumentFormat.OpenXml` package. `ComparisonConfig` builds the project a second time with `Upstream=true`, which leaves out everything else. So those files can only use what both libraries have. They also have to compile for net472, where `NetFramework=true` builds only them.
- BenchmarkDotNet reports what was allocated, not what stays in memory. `dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -- retained` prints what a loaded worksheet keeps. For upstream's package, add `-p:Upstream=true --artifacts-path` with another folder, because the two builds can't share one.
- The `Generator*` benchmarks run the generator on the real files in `data/`. A build with `-p:Regenerate=true` runs it once for each target framework, and every measurement starts with newly read models, so that caching in them isn't mistaken for a speedup.
- Building needs the .NET 11 SDK, because the MarkdownSnippets build task only runs on it.
- The solution has to stay in `src`: ProjectDefaults writes `.editorconfig` to the folder above the solution.
- Tests run on net11.0, plus net472 on Windows. Packages that .NET already includes must only be referenced for net472, or restore fails on Ubuntu (NU1510) but not on Windows. To check locally, restore a separate copy with `-p:TestTargetFrameworks=net11.0 -p:Configuration=Release`.
- Only Release treats warnings as errors. That includes the .NET analyzers and NuGet vulnerability warnings, so a newly reported vulnerable package fails restore.
- Only a Release build runs the analyzers on the library, the trim analyzer included. Without them, a full Debug build takes about 18 seconds, not 30. So a Debug build doesn't report what they find, such as reflection that would break trimming.
- Build output goes to `artifacts/`, and a Release build also writes the package to `nugets/`.

## Shared settings and docs

- [ProjectDefaults](https://github.com/SimonCropp/ProjectDefaults) supplies the language version, nullable and implicit usings, signing (`src/key.snk`), the package icon (`src/icon.png`) and readme (`src/nuget.md`), and most package metadata. Don't repeat those settings in the props or project files.
- It also overwrites the root `.editorconfig` on each build, so put local rules in `src/OfficeOpenXml/.editorconfig`.
- The code in `readme.md` and `docs/` is copied by MarkdownSnippets from the regions in `src/OfficeOpenXml.Tests`, when the tests project builds. They are in `Snippets`, `Samples`, `Word/WordSamples.cs` and `Streaming`. Edit the code there. The code of `docs/Html.md` and the HTML example in the readme are in `src/OfficeOpenXml.Html.Tests/Samples`. `src/nuget.md` has plain code blocks, because nuget.org doesn't render the HTML that MarkdownSnippets adds.
- The `docs/HowTo*.md` guides are based on the samples in [OfficeDev/open-xml-docs](https://github.com/OfficeDev/open-xml-docs), which is MIT licensed. The code of each is in the class with its name in `Snippets`, such as `ExcelGuide`. Each method there has a test that validates the document it changed. Write the text anew, and leave out what Microsoft quotes from the ISO standard, because the license does not cover it.

## Architecture

### Most of the code is generated

The element and part classes come from a Roslyn source generator, not from files in `src/OfficeOpenXml`:

1. `data/` holds JSON describing the schemas, parts, namespaces and schematron rules. Its readme says it is produced by a separate Microsoft back end and shouldn't be edited by hand. It is kept the same as upstream's, so it uses their namespaces. `OpenXmlGeneratorDataSource.Deserialize` renames them as it reads. To fix a wrong schematron rule, add it to `SchematronCorrections` in the models project, a wrong type to `SchemaCorrections`, and the wrong children of a part to `PartCorrections`. `SmartTags` and `PivotCharts` have the corrections of types that belong together. A correction of a type or part throws when the data isn't wrong in the way it expects, which fails the build. Remove it then, if upstream corrected the data. `SchemaCorrections` can also rename a type or add one, and gives those their class. A class stays in the namespace of its schema file when its element is renamed to another prefix. A correction that adds a child has to put it at its place in `Children` as well as in the particle, because the properties and `Word/SchemaOrder.Table.cs` have the order of `Children`. For a type that can have any element, `AddKnownElements` lists the ones that are read as their class.
   `data-additions/` has the namespaces that upstream doesn't have, in the same format and with upstream's names. The schemas are in Microsoft's documents, such as MS-PPTX. The parent of a new element is still corrected in `SchemaCorrections`. When upstream adds one of the namespaces, the generator fails with a duplicate key, so remove the files here then.
2. `src/OfficeOpenXml.Generator` is the source generator. The models and code writers it uses are in `src/OfficeOpenXml.Generator.Models`.
3. `OfficeOpenXml_Generator_*` properties in the csproj pick what to generate.
4. `src/generated/` holds the output, and is committed. A normal build compiles those files and doesn't run the generator, because the output rarely changes and the generator is slow.
5. A build with `-p:Regenerate=true` runs the generator, compiles its output, and replaces the files in `src/generated/` when the net11.0 version compiles.

Never edit `src/generated/`. After changing the generator or `data/`, regenerate and commit the updated files. Until then the library is built from the old ones, so a change to the generator has no effect on it. CI deletes them in one job, regenerates and fails if anything differs. So the generator sorts and compares text by ordinal, never by the culture of the computer. To add members to a generated class, write a partial class under `src/OfficeOpenXml/Schema` or `Packaging` (`TableRow.cs` is a small example).

Generated code writes a class of its own namespace without the namespace. Inside an element class, a member with the name of such a class hides it. The generator knows the members it writes, and keeps the namespace where one of them would hide the class. It can't see hand-written members, so one with the name of a generated class makes the generated code fail to compile, as the `Annotation` method of `OpenXmlElement` did (`CS0119`). Add the name to `handWrittenMembers` in `OpenXmlGeneratorServices` then, and regenerate.

A cref is written without `OfficeOpenXml.`, such as `Wordprocessing.Border`. It keeps that where a class or namespace around it hides the next part of the name, as the `Drawing` class in `Wordprocessing` does. `FindCrefName` in `OpenXmlGeneratorServices` decides.

The generated code creates particles with the methods of `Particle`, and their children are always in `[]`. Don't make them `params`: the trim analyzer goes through nested arrays twice at every level, and a Release build then doesn't finish.

Nullable is enabled everywhere, so don't add `#nullable enable` or turn it off in a project. Generated files are the exception: the compiler ignores the project's setting in a file that starts with `// <auto-generated />`, so the generator writes the directive.

Every generated file starts with `// <auto-generated />` and `#pragma warning disable`, so a build reports errors in generated code but no warnings. The files of a schema turn `CS1574` on again, so a cref that doesn't find its class fails a Release build. The files are started in three places, and `EveryFileStartsWithTheSameTwoLines` in the generator tests checks all of them.

A mistake in the data makes the generator throw. A regenerating build shows that as `CS8785`, with the type and the message of the exception and nothing else, so the message has to say what is wrong and where. For a file that isn't valid JSON, it names the file and the line. Diagnostics that the generator reports itself are dropped when it throws, so it doesn't report any.

### Where upstream's four projects went

Upstream's projects are named `DocumentFormat.OpenXml*`, with separate ones for Framework, Features and Linq. They are all in `src/OfficeOpenXml` here:

- **Framework**: same relative paths, so `src/DocumentFormat.OpenXml.Framework/Packaging` is now in `src/OfficeOpenXml/Packaging`. This is everything not tied to a schema, including `OpenXmlElement`, readers and writers, simple types, features and validation.
- **Features**: `Features/ElementEvents`, `Features/ParagraphId` and `Features/RandomNumberGenerator`.
- **Linq**: `Linq/`, along with the generated `XName` constants.

Their tests, and `Packaging.Tests`, are in the `Framework`, `Features`, `Linq` and `Packaging` folders of `src/OfficeOpenXml.Tests`.

When merging from upstream, check that new files in the old folders end up in the new ones, and change `DocumentFormat.OpenXml` to `OfficeOpenXml` in the new code. Leave `data/` as it is.

### Element metadata

Each generated element overrides `ConfigureMetadata`, which declares its schema type, attributes, allowed children, particle (child order and occurrence) and validators. `ElementMetadataFactoryFeature` builds this once per type and caches it. Parsing, typed child properties, attribute access and validation all read from it, so there is no per-element parsing code.

### Features

Behavior and state hang off `IFeatureCollection`, modelled on ASP.NET Core's request features ([docs/Features.md](docs/Features.md)). Lookups fall through from element to part to package to the shared defaults. Reach for an existing feature before adding a field to `OpenXmlPackage` or `OpenXmlPart`.

Opening a document runs a middleware-style pipeline of `Use(...)` steps that set these features up. The default pipeline is `UseDefaultBehaviorAndLockBuilder` in `Builder/OpenXmlPackageBuilder.cs`.

### Saving

Saving only writes the parts whose root element `IsChanged`, so a change that isn't noticed is lost. Everything that changes an element has to call `MarkChanged`. A value such as `cell.StyleIndex` can be changed without its element knowing, and elements in two documents can share one. So everything that sets the value of an `OpenXmlSimpleType` calls its `MarkChanged`, which stores the current `SaveNumber`, and each part looks for values with the number of its last save or a later one. After a root element was saved to its own part, it counts as unchanged again. The items of a `ListValue` don't know their list either, so once it has handed them out, it compares them with its text. Add each new way to change an element to `UnchangedPartTests`.

Text can have characters that XML doesn't allow, such as `\u0002`, and an `XmlWriter` throws for them. So everything that writes text or an attribute of an element gets it from `XmlText.Get`, which writes them as `_x0002_` in the elements of Excel and leaves them out elsewhere, as Office does.

### The same bytes each time

Writing the same document again gives the same file, and `SameBytesTests` checks it. System.IO.Packaging doesn't do that, so don't let it choose anything:

- `PackageFeatureBase` counts the IDs of relationships over the whole package. An ID isn't used again after its relationship was removed, because an element can still have it.
- `AddCorePropertiesPart` creates `/docProps/core.xml` right before the package is flushed or closed. The package only looks for that part when it writes the properties, and creates one with a random name if there is none. `OpenXmlPackage.Save` then loads it, or the document wouldn't know the part.
- `ZipHeaders` changes the time and the operating system in the headers after the package was closed. `WriteTrackingStream` knows whether it was written at all, because a document that wasn't changed has to stay as it is.

Don't use `Guid.NewGuid`, `Random` or the current time for anything that is written.

### Validation

`OpenXmlValidator` checks the package structure, then walks each part's elements twice: once against the schema particles, once against the semantic constraints generated from the schematron rules. Results depend on the `FileFormatVersions` passed in.

The schema has regular expressions as text, but the library doesn't use `Regex`, because creating them took 13 to 15 ms of validating the first document in a process. `SchemaPattern` has code for each, and throws for a pattern that it doesn't have. When a merge from upstream brings a new pattern, `SchemaPatternTests` fails until there is code for it. The test compares every pattern in `src/generated/` with a real `Regex`, so add a value that matches the new one to its `examples`.

## Constraints

- The library targets net472, net10.0 and net11.0, set in the root `Directory.Build.props`. For code that differs between .NET Framework and .NET, use `#if NET` or `#if NETFRAMEWORK`. Nothing differs between net10.0 and net11.0.
- [Polyfill](https://github.com/SimonCropp/Polyfill) supplies newer .NET APIs on net472 and in the generator, which has to stay on netstandard2.0 because the compiler loads it. On net472 the package depends on `Microsoft.Bcl.HashCode`, because Polyfill doesn't have `HashCode`, and on `System.Memory`, for spans. `HashCode.Add` with a comparer throws for null there, where the one in .NET doesn't, so call it without a comparer. Some polyfills that take a span copy it to a string or array first, such as `decimal.TryParse`, `StringBuilder.Append` and `Convert.ToHexString`. So a span saves nothing there on net472.
- A compiler only loads the generator when it has everything the generator was built with. So `Microsoft.CodeAnalysis.CSharp` can't be newer than the compiler of the SDK in `global.json` (`CS9057`), and `System.Text.Json` and `System.Collections.Immutable` can't have a later major version than the .NET that the compilers and the generator tests run on.
- Internal types aren't in a namespace. The exception is the `Ns` class at the top of each generated schema file, which only that file can use. `Squash.xml` relies on this to tell them from polyfills. `Ns` only has constants, for the namespaces of the elements, so Squash removes it.
- Release builds run [Squash](https://github.com/SimonCropp/Squash), which removes internal code that nothing public uses, mostly polyfills. `src/OfficeOpenXml/Squash.xml` keeps the library's internal types for the tests. Internal members of public types aren't kept, so a test that uses one that the library doesn't need compiles in Debug but not in Release. The same goes for polyfills. The compiler inlines constants, so the library never needs its internal ones. What was removed is listed in `artifacts/obj/OfficeOpenXml/release_*/Squash/removed.txt`.
- This will ship as a new package, so nothing checks it for breaking changes against upstream's packages. The first release is 0.1.0, and versions before 1.0.0 can have breaking changes. Once 1.0.0 is published, set `PackageValidationBaselineVersion` in `src/OfficeOpenXml/OfficeOpenXml.csproj`.
- The version is set in `Directory.Build.props`, except in a tagged build, where it is the tag. `AssemblyVersion` there stays 1.0.0 whatever the version is, as in the other Papyrine repositories.
- `changelog.md` becomes the release notes of the package, so add each version to it before tagging. nuget.org shows it as plain text.
- `nuget.config` only allows packages that nuget.org has signed.
- Schema changes also change the `*.verified.json` files in `src/OfficeOpenXml.Tests`, which list the children, particles and part constraints of the whole schema.

## CI

- Upstream's workflows for signing, code coverage, CodeQL and agents are removed.
- Dependabot looks for packages in `src`, because it only finds a solution that is directly in its folder. `.github/dependabot.yml` ignores the versions that would break the build, such as a compiler newer than the one of the SDK.
- Pushing a tag such as `1.2.3` builds that version, and publishes it to nuget.org if everything passes and the tag is on `main`. `milestone-release.yml` creates the GitHub release for the tag, and lists the issues of the milestone with the same name in it. It is the same file as in the sibling repos.
- Don't bring in upstream's tags, because a tag here means a release of this package. `git fetch upstream --no-tags` keeps them out of the clone.
- Build tests Release on Windows (net472 and net11.0) and Ubuntu (net11.0), plus one Debug job on Windows because the library's assertions only run in Debug. The Ubuntu job also regenerates `src/generated/` and checks that nothing changed, so it is the only one that tests the generator's output and not the committed files, and the Windows Release job uploads the package. TUnit writes the test results to the summary of each run, and snapshots that don't match are uploaded.
- Benchmarks only run when started by hand: `gh workflow run benchmarks.yml`.
- Pushes that only touch `docs/` or markdown files only start `on-push-do-docs.yml`, which commits any snippet changes to the branch.
- The AOT workflow publishes `src/OfficeOpenXml.AotSamples`, which compiles the files in `src/OfficeOpenXml.Tests/Samples`. Only code that its `Program.cs` calls is checked, so add new samples there. It only uses AOT in Release. The workflow sets `SamplesPublishAot`, not `PublishAot`, because the netstandard2.0 generator projects can't be AOT compiled.
