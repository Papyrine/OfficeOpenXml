# Todo

What is left to do in this repository. It comes from six places:

- Reviewing the open pull requests of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK/pulls) on 2026-12-24. All 49 were read and compared with this fork, which already has everything on upstream's `main` up to `431ab05c`.
- The work on saving, allocations, streaming and [the guide for upgrading from OpenXmlKit](docs/UpgradeFromOpenXmlKit.md). Items without a pull request number are mostly from that.
- Comparing the speed with upstream's package, and the earlier work on the generator, tests, CI and releases. These items were added later on 2026-12-25 and checked with commit `9e17832d`.
- Opening every test document and reading all of it, on 2026-12-25 with commit `d5444535`. What it gave is done. `EveryDocumentTests` in `src/OfficeOpenXml.Tests` now does that reading as a test, and its snapshot lists what couldn't be read.
- Profiling the test suite of [Morph](https://github.com/Papyrine/Morph), which uses this library, on 2026-12-28. What it gave for section 4 is done, and the items that name it in sections 5, 6 and 8 are left. The code that they name was checked with commit `5e70a44a`.
- Comparing the schema files with ISO 29500 and Microsoft's specifications, and trying what differed with Office 16.0, on 2026-12-29 up to commit `e613b33e`. That gave the first seven items of section 5.

The upstream pull requests themselves were not run, so their speed and memory numbers are their authors' claims.

For every item:

- Port the code by hand, because the paths, namespaces and code style differ. Upstream's new tests need converting from xunit to TUnit.
- Update [docs/Differences.md](docs/Differences.md) in the same change, then link the commit in a separate commit.
- [claude.md](claude.md) has the commands to build, test and run the benchmarks.
- Format changed files with ReSharper's command line tools. Without `--toolset-path` it can use the wrong MSBuild and format nothing, without failing:

  ```bash
  jb cleanupcode src/OfficeOpenXml.slnx --no-build --toolset-path="C:/Program Files/dotnet/sdk/<version>/MSBuild.dll" --profile="Built-in: Reformat Code" --include="<path relative to src>"
  ```

Paths to code are relative to `src/OfficeOpenXml`, unless they start with `src/`. [Reviewed commits](#reviewed-commits) lists the version of each pull request that this is based on.

## 1. Decisions

- [ ] **Offer more fixes to upstream.** Upstream still has the bugs that `docs/Differences.md` lists as fixed here. Four are reported, on 2026-12-29: the lost text of comments ([#2182](https://github.com/dotnet/Open-XML-SDK/issues/2182)), the lost edits to list values ([#2183](https://github.com/dotnet/Open-XML-SDK/issues/2183)), the lost content with `WriteElementAsync` ([#2184](https://github.com/dotnet/Open-XML-SDK/issues/2184)) and the crash in `HexBinaryValue.Create` ([#2185](https://github.com/dotnet/Open-XML-SDK/issues/2185)). Follow those first. Whether they already have an issue wasn't checked for all of the others.

## 2. Bug fixes

[docs/Differences.md](docs/Differences.md) lists the fixes with their commits, and section 5 has what they left open.

- [ ] **A clone doesn't keep the settings that it was given.** Lowest priority, found on 2026-12-29. `Clone(stream, isEditable, openSettings)` with `AutoSave = false` gives a document whose `AutoSave` is true, because `CopyFrom` replaces its settings with those of the document that it copies. Upstream does the same.

## 3. Schema fixes

`data/` has to stay the same as upstream's, so these can't be ported as edits to it. Add each to `SchemaCorrections` in `src/OfficeOpenXml.Generator.Models`, as the one for the filters of Excel:

- A correction first checks that the data is still wrong in the way it expects, and throws when it isn't. That fails the build, so it is noticed when upstream fixes the data.
- It can also rename a type, or add one and give it a class, as for the `x:securityDescriptor` of a protected range. The names of the classes are in `data/typed`.
- After changing the generator, build and commit `src/generated/` and the `*.verified.json` files.
- Check with the Office application what it reads and writes, where there is one to check with. For the filters, Microsoft's notes on the standard say that Excel wants values or dates, but Excel 16.0 reads and writes both in one list.

Nothing is planned. Section 5 has what isn't known yet.

## 4. Performance

`docs/Differences.md` has the results of the `Scenarios` benchmarks at `4a5351ce`, and on .NET Framework at `387e4cd7` from one process each. `docs/Streaming.md` has those of the streaming benchmarks.

- [ ] **System.IO.Packaging 11 makes editing cost more on .NET 11.** 0.3.0 depends on 10.0.2, and 0.4.0 on 11.0.1. That stays, as decided on 2026-12-28. It is reported as [dotnet/runtime#139947](https://github.com/dotnet/runtime/issues/139947). What is left is to follow that issue, and maybe to avoid the cost here. Measured on 2026-12-28 with the library at `d48065f8` and only the version of the package changed:
  - Updating a cell and saving allocated 18.85 MB with 10.0.2 and 20.41 MB with 11.0.1. Replacing text in a presentation allocated 5.80 MB and 6.13 MB.
  - In a loop with a stopwatch, updating a cell took 42 ms with 10.0.2 and 55 ms with 11.0.1. Nearly all of that was .NET collecting garbage in the background while the sheet was loaded. With `DOTNET_gcConcurrent=0` it took 47 to 49 ms and 49 to 50 ms. The `Scenarios` benchmarks don't show it: `main` with 11.0.1 took as long as `d48065f8` with 10.0.2. For the presentation there was no difference in time.
  - The cause: to not decompress content that is replaced anyway, `ZipStreamManager` in version 11 opens a part that is overwritten with `ZipArchiveEntry.Open(FileAccess.Write)`. That starts with an empty `MemoryStream`, which doubles until the part fits. Version 10 used the buffer that the part was read into. This is from [dotnet/runtime#129698](https://github.com/dotnet/runtime/pull/129698), and the code was still the same on their `main` on 2026-12-28. The new code is only in the net11.0 assembly of the package, and saves time and memory for parts that are only read. Overwriting a part without reading it first allocates more too.
  - A `MemoryStream` that starts with the size of the old content would avoid most of it. That is a change to System.IO.Compression. The issue suggests it.
  - This library could avoid it by overwriting an existing part with `GetStream(FileMode.Open, FileAccess.ReadWrite)` and `SetLength(0)`, where it now uses `FileMode.Create`. That decompresses the old content again, as version 10 did. With System.IO.Packaging alone, reading and overwriting a part of 10 MB took 6.4 ms and allocated 9.8 MB with 10.0.2, 10.5 ms and 32.8 MB with 11.0.1, and 6.5 ms and 9.8 MB with 11.0.1 this way. For 1.5 MB the times were 0.91, 1.09 and 0.93 ms, and it allocated 1.5, 4.1 and 1.5 MB.
  - Tried in this library on 2026-12-29 for every part that is overwritten, and not kept. Updating a cell allocated 19.8 MB, where it is 21.4 MB, with no difference in time that was larger than the noise. Replacing text in a presentation allocated 0.05 MB more. Overwriting a sheet that wasn't read with a small one took 1.25 ms and 2.1 MB, where it is 0.14 ms and 0.5 MB, because the old content is decompressed for nothing.
  - The same change makes `part.GetStream(FileMode.Open, FileAccess.Read)` return a stream that can't seek when the document is open for editing, unless the part isn't compressed or was changed. With 10.0.2 it could. Nothing in this library, Morph, Parchment or Excelsior was found that seeks in one.

How to measure, for the next change:

- On a computer with fast and slow cores, a process can run on either. On an Intel Core Ultra X7 358H the same benchmark took 763 µs in one process and 227 µs in another. In the same run, another benchmark took twice as long with this library as with upstream's, and 41% less time when both ran on the fast cores. Limit the run to the fast ones, by setting the affinity of the PowerShell session that starts it. The processes it starts get the same: `[Diagnostics.Process]::GetCurrentProcess().ProcessorAffinity = 0xF` for the first four.

- Ask the maintainer before starting a run. All of the scenarios take about 55 minutes, and the computer has to be idle. For one change, only run the scenarios that it affects, with `--filter`. Add `--launchCount 1` for a first look in one process.
- Start when the CPU use has been below 10% for half a minute, and log it during the run, for example with `typeperf`. Other builds on the same computer change the results.
- Each scenario runs in three processes. `*-report-full-compressed.json` has the times of each. Only trust a difference that shows in all three, because processes with the same library differed by up to 12%.
- Compare the two libraries within one run. In a second run on the same day, the times of upstream's package were up to 10% higher, and its first use in a new process took a quarter of the time.
- A run that is stopped leaves the folder `src/OfficeOpenXml.Benchmarks/.bdn` behind. Git ignores it, and it can be deleted.
- After a change that the scenarios show, run all of them and update the measurements in `docs/Differences.md`: the tables, the commit and the summary in bold.
- The streaming benchmarks take about 10 minutes: `--filter "*ForwardOnlyBenchmarks*" "*FileSpreadsheetBenchmarks*" "*FileWordBenchmarks*" "*NonSeekableSpreadsheetBenchmarks*" "*NonSeekableWordBenchmarks*" "*WorksheetRowsBenchmarks*"`.

## 5. Investigations

- [ ] **Elements in Microsoft's schemas that still have no class.** None is in a test document, and they are kept as `OpenXmlUnknownElement`.
  - `python`, `p1510:revInfo`, `pc:chgInfo` and `pc226:cmChg` are the roots of parts, so each needs a class for its part too. Python wasn't tried, because Excel runs it in Microsoft's cloud. The other three are written when several people edit a presentation.
  - `x15:timelinePivotFilter`: Excel 16.0 opened one that was written by hand and dropped it. Nothing is known to write `cx:dashboard`.
  - Not tried: `formatcode2`, `actions` of ink, `commentEntityInfo`, `xne:ref`, and `definedNames` and `macrosheet` of excel/2008/2.
- [ ] **Classes that no parent has.** So their elements load as `OpenXmlUnknownElement`.
  - `w15:collapsed`: Word 16.0 writes it in `w:pPr` for a heading that is collapsed by default, after the paragraph properties and before `w:rPr`, also in styles and `w:pPrChange`.
  - Not tried with Office: `p173:tracksInfo`, `p1710:readonlyRecommended`, `p202:designPr`, `p184:classification`, `p16:designElem`, `aanim:animPr`, `a16:cxnDERefs`, `x15:pivotTableServerFormats`, `x15:survey`, `x16:modelTimeGroupings`, `xlpcalc:*`, `xlpds:pivotCacheDataSource` and `c16:literalDataChart`.
- [ ] **Extensions without a `uri`.** `CommentPropertiesExtension`, for the reactions and tasks of PowerPoint comments, and `PlaceholderExtension` don't have the attribute in the schema files. So validation probably reports it, as it did for charts until `01ce8a10`. Not tried with a document.
- [ ] **Widths of tables in strict documents are reported as invalid.** `w:tblW`, `w:tcW` and cell margins with a unit, 34 in `Strict01.docx` for each version since Office 2010. Reading them works. The pattern of `w:w` in `w:CT_TblWidth` only allows a percentage.
- [ ] **Units in DrawingML.** The standard also allows a unit in 28 attributes such as `a:off/@x`. No strict test document has one, and it isn't known whether PowerPoint reads them.
- [ ] **Other values of enums that are in the standard but not here.** None was checked with Office.
  - Charts: `none` of `c:scatterStyle`, `auto` of `c:splitType`.
  - PowerPoint: `lastClick` of `p:cTn/@masterRel`, and `custom` of the `crypt` attributes of `p:modifyVerifier`.
  - Math: `inside` and `outside` of `m:mcJc`, and `inline`, `inside` and `outside` of `m:baseJc`.
  - Excel: `prompt` of `x:connection/@credentials`, `saka` of `x:filters/@calendarType`, `drill` and `formula` of `x:format/@action`, and `lin` and `other` of `x:textPr/@fileType`.
  - Word: `left` and `right` of `w:caption/@w:pos`, `docEnd` of the `w:pos` of footnotes, `both` of the `w:vAlign` of a cell, and `earth3` and `custom` of page borders.
- [ ] **Validation never checks the version of an enum value.** Nothing calls `EnumValue.IsInVersion`, so a value that Office 2013 added is accepted for Office 2007.
- [ ] **Why the whole generator gained less than its stages.** Low priority, because it only affects building this repository. `302ae0aa` made the stages about 34 ms faster together, but a full run only 16 ms (from 196 to 181 ms). It may be garbage collection. Those were measured on .NET 10 with an older compiler, so measure both versions again: `--filter "*Generator*"`.
- [ ] **`ElementParticle.TryMatchOnce` looks the wrong way round.** Lowest priority, seen while profiling Morph. In `Validation/Schema/ElementParticle.cs` it reports a match when the types are different, where `TryMatch` below it reports one when they are the same. Nothing was found that calls it on an `ElementParticle`, so it may never run. Not checked: whether upstream has the same. Fix it, or make it throw.

## 6. Dependencies

Dependabot is paused here, so these don't arrive on their own.

- [ ] The 11.0 versions of `System.Collections.Immutable` and `System.Text.Json` ([#2158]). Not yet. The generator is built with them, so it then asks for version 11.0.0.0 of them, and a compiler only has that when it runs on .NET 11. Tried with 11.0.1 on 2026-12-25:
  - The library still built, because the SDK in `global.json` runs its compiler on .NET 11.
  - The generator tests failed on both frameworks, on net10.0 with `FileNotFoundException: System.Text.Json, Version=11.0.0.0`. They would have to run on net11.0, or reference the packages themselves. They run on net11.0 now, so that is worth trying again.
  - The compiler of Visual Studio 18.13 has `System.Collections.Immutable` 10.0.10, so it couldn't load the generator. That wasn't run: the Build Tools on this computer can't build .NET projects.
  - Rider 2026.3.2 comes with .NET 10.0.15. Not checked which runtime it runs generators on.
- [ ] `Microsoft.CodeAnalysis.CSharp` 5.13.0 and later, once `global.json` asks for an SDK that has that compiler. With SDK 11.0.101, which has 5.12.0, the build fails with `CS9057`.
- [ ] BenchmarkDotNet 0.16.0, once it is released. The benchmarks use preview 2, which they need for .NET 11. Then check whether `OfficeOpenXml.Benchmarks.csproj` still needs its references to `Microsoft.Bcl.AsyncInterfaces` and `Microsoft.CodeAnalysis.CSharp`.
- [ ] ProjectDefaults 1.0.196. It turns PGO off for test projects, and server GC on, which `OfficeOpenXml.Tests` already has. With PGO off, the tests took 13.4 and 13.0 s, where it was 19.5 and 15.4 s. The project doesn't need its own `ServerGarbageCollection` then.
- [ ] Turn Dependabot back on. It was only paused until the fork had settled.
  - Remove the two `open-pull-requests-limit: 0` lines from `.github/dependabot.yml`, and the parts for things that are no longer here: `github/gh-aw-actions`, `coverlet.*`, `Microsoft.NET.Test.Sdk` and `Microsoft.Testing.Extensions.*`.
  - Turn on Dependabot security updates in the settings of the repository.
  - It may skip the versions in the five pull requests that were closed on 2026-12-24, until there are newer ones.
  - It will propose the versions in the first two items of this section, which break the build or the generator tests. Add `ignore` rules for them, or expect those pull requests to fail.

## 7. Release and other packages

Do these in order.

The latest version on NuGet is 0.4.0. 0.1.0, the first, was published on 2026-12-25. Releasing a version is described in the CI section of [claude.md](claude.md).

- [ ] **Publish 1.0.0.** The breaking changes that were waiting for a decision are done. This doesn't have to come before the items below.
  - Set the version in `Directory.Build.props` and add it to `changelog.md`. Pushing the tag `1.0.0` publishes it.
  - Push `main` first and wait for the Build and AOT workflows. The run of the tag builds and tests again before it publishes, but a tag on a commit that fails has to be moved.
  - Afterwards, set `PackageValidationBaselineVersion` in `src/OfficeOpenXml/OfficeOpenXml.csproj`, and change the version in the upgrade guide. Leave it unset until then: with 0.1.0 as the baseline, the breaking changes that 1.0.0 is for would fail the build.
  - A package that was built with 0.x needs a new release if it uses something that 1.0.0 removed or changed.
- [ ] **Make the repository VerifyTests/Verify.OfficeOpenXml public.** `Verify.OfficeOpenXml` 1.0.0 is on NuGet, but its repository is still internal. Parchment uses it in place of `Verify.OpenXml`, which only accepts documents from `DocumentFormat.OpenXml`.
  - It is a copy of [Verify.OpenXml](https://github.com/VerifyTests/Verify.OpenXml) 2.2.3, so a fix in one is usually needed in the other.
- [ ] **Link to the upgrade guide from the readme of OpenXmlKit.** All of its versions are deprecated on NuGet, with `OfficeOpenXml` as the replacement and a link to the guide. Its readme on GitHub doesn't mention either. Its repository could also be archived.
- [ ] **Verify the pages of Parchment's `NaughtyStringsTests` again.** Since Parchment `c5829d3`, these six tests only verify the document, not its page images or page text. Morph 2.0.0 draws characters that a font lacks with fonts installed on the computer, so the pages differed between this computer and CI. Low priority, because the documents are still verified in full.
  - `VerifyOfficeOpenXml.FontDirectory` limits Morph to the fonts in one directory, but it applies to every test, and a font that isn't there throws. So it needs a directory with every font that Parchment's tests use, or a setting for one test in Verify.OfficeOpenXml.
  - Any other test whose text has characters its font lacks can fail on CI in the same way.

## 8. Cleanup and CI

- [ ] **Run the benchmarks workflow once.** It last ran on 2026-12-23, before the move to .NET 11 and BenchmarkDotNet's preview. It runs every benchmark, which now includes the ones for the generator and the comparison with upstream, so check that it stays below GitHub's limit of 6 hours. If not, give the workflow a filter.
- [ ] **Test the built package.** The tests use the project, so CI doesn't notice when something is wrong with the package itself. These were only checked by hand: using it from apps on net10.0 and net472, using it next to `DocumentFormat.OpenXml`, and `OfficeOpenXmlAliases`, which comes from an MSBuild file in the package.
- [ ] **Build the benchmarks with upstream's package in CI.** Nothing in CI does, so nobody noticed when `fadd4491` broke it. It was only found by running a comparison while profiling Morph, and `28d70b5c` fixed it. One step in `build.yml` is enough: `dotnet build src/OfficeOpenXml.Benchmarks -c Release -p:Upstream=true --artifacts-path <another folder>`.
- [ ] Optional: add `.github/FUNDING.yml`, as in the other Papyrine repositories.

## Reviewed, nothing to do

- Already here: [#2042], [#2148], [#2149], [#2150], [#2164], [#2168], [#2169], [#2172], [#2173], [#2174], [#2176], [#2177], [#2178].
- [#2167]: the last namespace is remembered here too, but in a way that allocates nothing when it changes.
- [#2074]: the two ideas from its comments are here, for `InnerText` and for attributes that exclude each other. Its pool of string builders was left out.
- [#2094]: looking up child factories without allocating is here. [#2150] replaced the rest of it, and made [#1844] unnecessary.
- [#2076] adds cancellation tokens that are only checked once, before opening.
- [#1959] is a prototype for a single element.
- [#2151] would run `ObjectSizeTests` on net472 as well. It doesn't compile there (`CS8002`), because the tests are signed and ObjectLayoutInspector 0.2.0 has no strong name.
- Closed upstream, but already here: [#2171] is in `d9b2f3e2`, and [#2058] became `OfficeOpenXml.Streaming`.
- A write-only mode for `Create`, like the one in [#2058], would gain little over streaming. Writing 10,000 rows of 10 cells took 50 ms with streaming and 54 ms with the normal API, although streaming allocated 8.5 MB and not 21.6 MB. Measured before `d9b2f3e2`.
- Faster XML writing: writing a worksheet's elements took about as long as copying the same XML with .NET's own `XmlReader` and `XmlWriter`.
- `Descendants` with an array of structs in place of its `Stack<OpenXmlElement>`, which avoids a type check for each element that has children. It took 11% to 15% less time than the version in `3931ee4b`, but needs a type of its own for about 0.1% of Morph's test run.
- `AggressiveOptimization` on the methods that load and save elements. Loading took 27% less time before the JIT had optimized the code, but 7.5% more afterwards.
- An async reader ([#2075], [#1910]). Neither can be ported: [#2075] still loads leaf elements synchronously, so it can block on a slow stream, and [#1910] is an unfinished draft. It would need its own design, and nobody asked for it.
- An option that keeps the default namespace of a root element ([#2180]). Saving `<workbook xmlns="...">` still gives `<x:workbook xmlns:x="...">`, which means the same. Parts that weren't changed keep their exact content.
- Upstream's own build, CI and versions: [#2059], [#2105], [#2124], [#2135], [#2136], [#2137], [#2138], [#2161], [#2170].

## Reviewed commits

The last commit of the pull requests that are still open and not ported as a whole. If one has newer commits, look at what they change first.

| Pull request | Commit |
|---|---|
| [#1910] | `e2d7badc` |
| [#2075] | `7aa9cc01` |
| [#2151] | `0d74d1bc` |
| [#2158] | `84974905` |
| [#2180] | `bb81df48` |

[#1844]: https://github.com/dotnet/Open-XML-SDK/pull/1844
[#1910]: https://github.com/dotnet/Open-XML-SDK/pull/1910
[#1959]: https://github.com/dotnet/Open-XML-SDK/pull/1959
[#2042]: https://github.com/dotnet/Open-XML-SDK/pull/2042
[#2058]: https://github.com/dotnet/Open-XML-SDK/pull/2058
[#2059]: https://github.com/dotnet/Open-XML-SDK/pull/2059
[#2074]: https://github.com/dotnet/Open-XML-SDK/pull/2074
[#2075]: https://github.com/dotnet/Open-XML-SDK/pull/2075
[#2076]: https://github.com/dotnet/Open-XML-SDK/pull/2076
[#2094]: https://github.com/dotnet/Open-XML-SDK/pull/2094
[#2105]: https://github.com/dotnet/Open-XML-SDK/pull/2105
[#2124]: https://github.com/dotnet/Open-XML-SDK/pull/2124
[#2135]: https://github.com/dotnet/Open-XML-SDK/pull/2135
[#2136]: https://github.com/dotnet/Open-XML-SDK/pull/2136
[#2137]: https://github.com/dotnet/Open-XML-SDK/pull/2137
[#2138]: https://github.com/dotnet/Open-XML-SDK/pull/2138
[#2148]: https://github.com/dotnet/Open-XML-SDK/pull/2148
[#2149]: https://github.com/dotnet/Open-XML-SDK/pull/2149
[#2150]: https://github.com/dotnet/Open-XML-SDK/pull/2150
[#2151]: https://github.com/dotnet/Open-XML-SDK/pull/2151
[#2158]: https://github.com/dotnet/Open-XML-SDK/pull/2158
[#2161]: https://github.com/dotnet/Open-XML-SDK/pull/2161
[#2164]: https://github.com/dotnet/Open-XML-SDK/pull/2164
[#2167]: https://github.com/dotnet/Open-XML-SDK/pull/2167
[#2168]: https://github.com/dotnet/Open-XML-SDK/pull/2168
[#2169]: https://github.com/dotnet/Open-XML-SDK/pull/2169
[#2170]: https://github.com/dotnet/Open-XML-SDK/pull/2170
[#2171]: https://github.com/dotnet/Open-XML-SDK/pull/2171
[#2172]: https://github.com/dotnet/Open-XML-SDK/pull/2172
[#2173]: https://github.com/dotnet/Open-XML-SDK/pull/2173
[#2174]: https://github.com/dotnet/Open-XML-SDK/pull/2174
[#2176]: https://github.com/dotnet/Open-XML-SDK/pull/2176
[#2177]: https://github.com/dotnet/Open-XML-SDK/pull/2177
[#2178]: https://github.com/dotnet/Open-XML-SDK/pull/2178
[#2180]: https://github.com/dotnet/Open-XML-SDK/pull/2180
