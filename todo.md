# Todo

What is left to do in this repository. It comes from three places:

- Reviewing the open pull requests of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK/pulls) on 2026-12-24. All 49 were read and compared with this fork, which already has everything on upstream's `main` up to `431ab05c`.
- The work on saving, allocations, streaming and [the guide for upgrading from OpenXmlKit](docs/UpgradeFromOpenXmlKit.md). Items without a pull request number are mostly from that.
- Comparing the speed with upstream's package, and the earlier work on the generator, tests, CI and releases. These items were added later on 2026-12-25 and checked with commit `9e17832d`.

The bugs in sections 2 and 3 were reproduced again on 2026-12-25 with commit `e55d85a5`, on net10.0 and net472 unless an item says otherwise. The upstream pull requests themselves were not run, so their speed and memory numbers are their authors' claims.

For every item:

- Port the code by hand, because the paths, namespaces and code style differ. Upstream's new tests need converting from xunit to TUnit.
- Update [docs/Differences.md](docs/Differences.md) in the same change, then link the commit in a separate commit.
- [claude.md](claude.md) has the commands to build, test and run the benchmarks.
- Format changed files with ReSharper's command line tools. Without `--toolset-path` it can use the wrong MSBuild and format nothing, without failing:

  ```bash
  jb cleanupcode src/OfficeOpenXml.slnx --no-build --toolset-path="C:/Program Files/dotnet/sdk/<version>/MSBuild.dll" --profile="Built-in: Reformat Code" --include="<path relative to src>"
  ```

Paths to code are relative to `src/OfficeOpenXml`, unless they start with `src/`. Each bug has a snippet in [Reproductions](#reproductions), and [Reviewed commits](#reviewed-commits) lists the version of each pull request that this is based on.

## 1. Decisions

- [ ] **Invalid XML characters ([#2064]).** Saving text that contains one, such as `\u0002`, throws an `ArgumentException`. Should saving remove them by default, only when asked, or not at all? Suggested: by default, using the existing `XmlChars` and not the pull request's own sanitizer. The downside is that characters disappear without an error.
- [ ] **Default namespaces ([#2180]).** Saving `<workbook xmlns="...">` turns it into `<x:workbook xmlns:x="...">`. Should `OpenSettings.PreserveDefaultNamespace` be added, and should it be on by default? Matters less than it did, because parts that weren't changed now keep their exact content. Suggested: decide after section 4, which changes the same code. The bug it exposed is in section 2 and doesn't need this decision.
- [ ] **Breaking schema changes.** Take [#1906] and [#1860] before 1.0.0, or not at all? Suggested: take both.
- [ ] **`Append(null)`.** [#2173] adds a public `Append(OpenXmlElement)`, which makes a literal `Append(null)` ambiguous, so it no longer compiles. Suggested: accept that.
- [ ] **Offer fixes to upstream.** Upstream still has the bugs that `docs/Differences.md` lists as fixed here. Should they be reported, or sent as pull requests? Suggested: start with the lost text of comments (`780e4400`) and the lost edits to list values in section 2, because both lose data without an error. A search on 2026-12-25 found no issue or pull request for those two, or for the crash in `HexBinaryValue.Create`. The other fixes weren't searched for.

## 2. Bug fixes

- [ ] **Attributes lost when processing markup compatibility ([#2181]).** Opening with `ProcessAllParts` for Office 2013 or later drops attributes from earlier versions, such as the value of `w14:ligatures`, and saving loses them.
  - `HasVersion` in `Framework/NamespaceExtensions.cs` compares with `==`. Change it to `version.AtLeast(resolver.GetVersion(ns))`.
  - In `src/OfficeOpenXml.Tests`, `OpenXmlNamespaceTests.NamespacePrefixTest` and many error counts in `DocxTests01` expect the wrong behavior. Check each new count, because this fork's validation differs from upstream's.
- [ ] **Strict files corrupted after deleting a part ([#2156]).** After deleting a worksheet and saving, its relationship is still in the file. Opening the file again works, but reading its worksheets throws `Part: /xl/worksheets/sheet1.xml doesn't exist in the package`. Opening and closing a strict file without reading anything also leaves strict relationship types in `_rels/.rels`. In `Features/StrictNamespaceExtensions.cs`.
- [ ] **Comparing elements ([#2179]).** In `Equality/OpenXmlElementEqualityComparer.cs`. Keep the fix for comments and text nodes from `780e4400`.
  - A malformed attribute value throws a `FormatException`.
  - Unknown elements with different names or text are equal.
  - Identical list values, such as `sqref`, are never equal.
- [ ] **Percentages such as `"50%"` ([#2065]), together with [#2175].** `Value` throws and `HasValue` is false. In `SimpleTypes/Int32Value.cs`, and `TryParse` is in `SimpleTypes/OpenXmlSimpleValue.cs`. In the theme of `Strict01.docx`, none of the 7 `a:tint` values can be read (only checked on net10.0).
  - `Int32Value.TryParse` from [#2175] has to accept `%` as well.
  - Use `int.TryParse` instead of the pull request's try/catch in `IsValidText`.
- [ ] **Macros kept by `ChangeDocumentType` ([#2039]).** Changing docm to docx keeps the `VbaProjectPart`. The pull request only fixes Word, but xlsm to xlsx and pptm to pptx have the same bug.
  - `ChangeDocumentType` is in `Packaging/TypedPackageFeatureCollection.cs`.
  - Use the recursive delete, `DeletePartsRecursivelyOfTypeBase` in `Packaging/OpenXmlPartContainer.cs`, because the glossary document can have these parts too.
  - Assert on `[Content_Types].xml` as well. See the investigation in section 5.
- [ ] **Missing `rels` content type ([#2090]).** `MainDocumentPart` is null and nothing is thrown. Throw an `OpenXmlPackageException` instead, as upstream's reviewers asked.
  - The package is opened in `InitializePackage`, in `Features/StreamPackageFeature.cs`.
  - Look for the content type `application/vnd.openxmlformats-package.relationships+xml`, not for the extension `rels`, which can be different.
  - Don't port the pull request's code. It edits a copy in memory, so changes never reach the caller's stream, and it hides every exception.
- [ ] **A root element ignores its own prefix (part of [#2180]).** A worksheet that declares `xmlns:main` is written as `<x:worksheet>`, with children that use `main:`. `OpenXmlPartRootElement.WriteTo` calls `LookupNamespaceLocal(NamespaceUri)`, but needs `LookupPrefixLocal`.
- [ ] **Event tests that can't fail ([#2160]).** The insert and remove tests in `src/OfficeOpenXml.Tests/OpenXmlElementContextTests.cs` pass `(element, element)`, so they wouldn't notice if the element and its parent were swapped. Pass `(element, parent)` and assert on both.
- [ ] **Edits to list values are lost.** Changing an item of a list value such as `sqref` can do nothing, and saving then keeps the old text. Upstream 3.5.1 does the same (only checked on net10.0). In `SimpleTypes/ListValue.cs`.
  - It happens after reading `HasValue` or validating the element. It also happens when `InnerText` is read, or the element is written, after the items were read.
  - The cause is that `InnerText` returns the text it has cached, and only adding or removing items clears that.
  - In the other cases it works, but only by accident. `Parse` subscribes to `CollectionChanged` before it adds the items, which clears the cache. `TryParse`, which `HasValue` uses, does it the other way around.
  - The same accident makes reading `Items` or using `foreach` count as a change, so the whole part is written again. Fix both together. If only the order in `Parse` is changed, every edit is lost.
  - Possible fix: mark the items as loaded when they are parsed, and have the list look at their `IsAsLoaded` before it returns its cached text or says that it is unchanged.
  - `UnchangedPartTests.ValuesNoticeTheirChanges` skips one check for `ListValue`. Remove that exception, and add tests for editing an item after each way of reading.
  - The part of [#2179] about list values changes how the same class is compared.
- [ ] **Test large binary values.** `HexBinaryValue.Create` crashes upstream for arrays of about 260 KB, and was fixed here in `bbbcf72e`, but no test uses a large array. Add one with 400,000 bytes to `src/OfficeOpenXml.Tests/SimpleTypes/HexBinaryValueTests.cs`. If the bug comes back, the test run ends with a stack overflow instead of a failed test.

## 3. Schema fixes

`data/` has to stay the same as upstream's, so these can't be ported as edits to it.

- [ ] **Add `SchemaCorrections` to `src/OfficeOpenXml.Generator.Models`**, like `SchematronCorrections`.
  - Apply it as soon as a `SchemaNamespace` is deserialized, because `SchemaType.KnownChildren` is cached. That is in `src/OfficeOpenXml.Generator/GeneratorExtensions.cs`, and in `GeneratorData.cs` for the benchmarks.
  - After changing the generator, build and commit `src/generated/` and the `*.verified.json` files.
  - Each correction should fail the build when it no longer matches anything, so that it is noticed when upstream fixes the data.
- [ ] **Excel filters that mix values and dates ([#2146]).** A valid `x:filters` with both `filter` and `dateGroupItem` reports `Sch_UnexpectedElementContentExpectingComplex`. Make `CT_Filters` a sequence that starts with an optional choice of filters.
- [ ] **PowerPoint equations ([#1941]).** `a14:m` is generated without children. Cloning it drops the equation (only checked on net10.0), and validating reports `Sch_InvalidChildinLeafElement`.
  - The pull request only allows `m:oMath`, but the document in [the bug report](https://github.com/dotnet/Open-XML-SDK/issues/1033) has `m:oMathPara`. Allow both, once section 5 confirms it.
  - Changes the base class of `TextMath`, so it is breaking after 1.0.0.
- [ ] **Remove obsolete chart properties ([#1906]).** `pictureOptions` and `bubble3D` were removed from five chart series types in Office 2013. Also remove their entries from `DataModelWriterExtensions`. Breaking after 1.0.0.
- [ ] **IDs of PowerPoint table rows and columns ([#1860]).** `a16:rowId` and `a16:colId` load as `OpenXmlUnknownElement`. Lowest priority, because nothing is lost. It also changes `data/typed`, so that needs correcting too.
- [ ] **A rule for bottom cell margins never runs.** Lowest priority. Seven rules are generated with the `@` still in the name, such as `new AttributeCannotOmitConstraint(builder.CreateQName("@w:type"))`, so they don't find the attribute and report nothing. They come from the five tests in `data/schematrons.json` that are only an attribute name.
  - Only `BottomMargin` is affected: a missing `w:type` or `w:w` isn't reported (only checked on net10.0). `BottomBorder` gets the same two rules, but doesn't have those attributes. The three for hyperlinks have the wrong name as well, `@a:id` and not `@r:id`, but a missing `r:id` is already reported by another rule.
  - The other margins don't have such a rule, so it may be better to leave them out in `SchematronCorrections` than to fix them. A fix makes some documents fail that pass today.

None of the test documents has `a14:m`, `a16:rowId`, `a16:colId` or mixed filters, so each needs a new one.

## 4. Performance

Do these in order.

- [ ] **Measure first.** The numbers in `docs/Differences.md` were measured at `7ee4f14f`, before the improvements in `d9b2f3e2` and `6132276a`. Run the `Scenarios` benchmarks again, and after each item below.
  - Ask the maintainer before starting a run. All of them should take about 40 minutes, and the computer has to be idle.
  - `ElementScenarios` is done. A run at `4a9792bb` was stopped on 2026-12-25, but it had finished that class and nothing disturbed it. These results aren't in `docs/Differences.md` yet:

    | | Upstream 3.5.1 | This fork | Time ratio | Upstream allocated | This fork allocated |
    |---|--:|--:|--:|--:|--:|
    | `BuildRunProperties` | 4,759 ns | 1,520 ns | 0.32 | 13,176 B | 1,112 B |
    | `BuildCell` | 117 ns | 79 ns | 0.68 | 416 B | 224 B |
    | `GetChild` | 90 ns | 51 ns | 0.57 | 384 B | 0 B |
    | `GetMissingChild` | 88 ns | 59 ns | 0.67 | 320 B | 0 B |
    | `HasAttributes` | 47 ns | 6 ns | 0.13 | 216 B | 88 B |
    | `WriteParagraphs` | 95.8 µs | 85.3 µs | 0.89 | 141,056 B | 113,056 B |

  - The others still have to be measured. `ReadCellsOfEditable` in `SpreadsheetScenarios` was added for the improvements, and has never been measured. To run everything except `ElementScenarios`, which should take about 30 minutes:

    ```bash
    dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -- --filter "*WordScenarios*" "*SpreadsheetScenarios*" "*PresentationScenarios*" "*StartupScenarios*"
    ```

  - Start when the CPU use has been below 10% for half a minute, and log it during the run, for example with `typeperf`. Other builds on the same computer change the results.
  - Each scenario runs in three processes. `*-report-full-compressed.json` has the times of each. Only trust a difference that shows in all three, because processes with the same library differed by up to 12%.
  - A run that is stopped leaves the folder `src/OfficeOpenXml.Benchmarks/.bdn` behind. Git ignores it, and it can be deleted.
  - Rough numbers from before the improvements, on net10.0. Setting four child properties of `RunProperties` allocated 14,040 bytes, where `AppendChild` allocated 440. Opening a workbook with 100,000 cells for editing and only counting them took 187 ms, where it took 136 ms with `AutoSave` off.
  - Then update the measurements in `docs/Differences.md`: the table, the commit, the summary in bold, and the sentence that says they are from before the changes.
- [ ] **Measure the streaming benchmarks here.** The numbers in `docs/Streaming.md` were measured in OpenXmlKit on .NET 10, and compare with upstream's package. The code is in `src/OfficeOpenXml.Benchmarks/Streaming`. Ask before starting this run too.
- [ ] **Look up child factories without allocating (part of [#2094]).** `Framework/Metadata/ElementFactoryCollection.cs` creates a temporary `ElementFactory` for each lookup. Only take that part, because [#2150] replaces the rest. It also makes [#1844] unnecessary.
- [ ] **Port the four stacked pull requests, one commit each.** Each of them also contains the commits of the ones before it, so the diffs on GitHub show too much. Use these instead, after `git fetch --no-tags https://github.com/dotnet/Open-XML-SDK pull/2169/head`:
  1. [#2148], `git diff 431ab05c 321b2be8`: elements keep less in memory. Claimed: 31% less for a large worksheet, together with [#2149].
  2. [#2149], `git diff 321b2be8 40a4c53e`: attribute values are created only when they are read.
  3. [#2150], `git diff 40a4c53e f5c01f40`: loading no longer gets slower with depth.
  4. [#2169], `git diff f5c01f40 62058e0e`: `ChildElements[i]` uses a cached array. Claimed: 165 µs to 64 ns with 100,000 children.

  These parts of the fork are different and have to keep working:
  - Upstream's `ElementState` is `ElementMetadataState` here.
  - `ElementMetadataFactoryFeature` has a fix for validating on several threads.
  - Saving uses `IsAsLoaded` and `MarkChanged` to find changed parts. A value created late from its loaded text has to count as loaded, and `UnchangedPartTests` has to pass.
  - `HasAttributes` no longer creates state for elements without attributes. `AllocationTests` covers it.
  - The sizes in `ObjectSizeTests` change.
- [ ] **Write start tags without a list of attributes ([#2174]).** In `OpenXmlPartWriter.WriteStartElement`. Should also remove the 4% extra memory of `OpenXmlWriter` that `docs/Differences.md` lists. After [#2149] it has to read `InnerText`, not `Value`, or it creates every value again. The async overload isn't covered by the pull request.
- [ ] **Don't make room for every attribute.** Since [#2045], `OpenXmlElement.GetAttributes` creates its list with room for every attribute that the type of element can have, instead of those that are set. It allocates 472 bytes for a `Row` with one attribute and 248 for a `Cell` with two, where 3.5.1 allocates 184 for each (only checked on .NET 11).
  - Count the attributes that have a value first.
  - [#2174] only stops `WriteStartElement` from calling it. `WriteStartElementAsync`, `OpenXmlDomReader`, `Streaming/WorksheetXml.cs` and apps still do.
- [ ] **`Append(OpenXmlElement)` ([#2173]).** Avoids an array for each call. Depends on the decision in section 1.
- [ ] **Parse qualified names without an array ([#2042]).** In `Framework/PrefixName.cs` and `MCContext.cs`. Small gain.
- [ ] **Remember the last namespace ([#2167]).** In `XmlConvertingReader.cs` and `Features/OpenXmlNamespaceResolver.cs`. Claimed: worksheets load 15% faster. It only remembers one namespace and allocates each time that changes, so also measure documents that switch often, such as Word documents with drawings.
- [ ] **Two ideas from the comments on [#2074].** Skip its pool of string builders.
  - `OpenXmlCompositeElement.InnerText`: return early for zero or one child. One child allocates 136 bytes now.
  - `AttributeMutualExclusive`: count the attributes first, and only build the text when there is an error.

## 5. Investigations

- [ ] **What `a14:m` can contain.** The definition of `CT_TextMath` wasn't found on the web pages of [MS-ODRAWXML](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/). Look in the PDF that they link to, and check a file saved by PowerPoint with an inline equation and one on its own line.
- [ ] **Other elements that are missing children.** Upstream [suspected](https://github.com/dotnet/Open-XML-SDK/issues/1033) that `a14:m` isn't the only one. Validate all the test documents, and list every element that reports `Sch_InvalidChildinLeafElement`.
- [ ] **Other values that can't be read.** Load all the test documents, and list every attribute that has text but where `HasValue` is false. So far only `%` was searched for. `Strict01.docx` is the only one that has it in DrawingML numbers, in 15 different attributes. Strict files can also have units, such as `1pt`.
- [ ] **Leftover `vbaProject` content type.** It stays in `[Content_Types].xml` even after the `VbaProjectPart` is deleted. Find out whether Office or virus scanners object to a docx that has it. If they do, find a way to remove it, because `System.IO.Packaging` has no API for that.
- [ ] **What else to delete with the macros.** Check whether `VbaDataPart`, `CustomizationPart`, the attached toolbars and Excel's macro sheets are allowed in documents without macros.
- [ ] **Child properties are still slow with many children.** They no longer allocate for each child, but version 2.10.1 was still much faster. Measured once with `ParagraphProperties` of a paragraph with 256 runs, on .NET 10:

  | | 2.10.1 | 3.5.1 | This fork |
  |---|--:|--:|--:|
  | Read, when there is none | 0.04 µs | 4 µs | 1.7 µs |
  | Set | 0.5 µs | 700 µs | 55 µs |

  - Setting searches the list of allowed children for each existing child. [Issue 2163](https://github.com/dotnet/Open-XML-SDK/issues/2163) has two ideas: a dictionary in `CompiledParticle.Find`, and one pass over the children in `ParticleCollection.Set` where there are now two.
  - Reading compares each child, and gets its metadata through `Features`, in `Framework/Schema/ParticleExtensions.cs`. Measure again after [#2150], which gives elements their metadata when they are parsed.
- [ ] **Escaping instead of removing.** Excel can store control characters in text as `_x0002_`. Check whether saving could do that where the schema allows it, so that nothing is lost. Relevant to [#2064].
- [ ] **Why two uses are slower than upstream.** Validating a Word document and writing a large worksheet with `OpenXmlWriter` both took 8% longer than with upstream's 3.5.1, measured at `7ee4f14f`. The cause isn't known.
  - Measure them again first: `Validate` in `WordScenarios` and `CreateWithWriter` in `SpreadsheetScenarios`. `d9b2f3e2` changed code that both use. Opening and validating the same document now allocates 5% less than with upstream, where it allocated slightly more before.
  - Both differences were in every process, so they weren't noise. Validating took 28.6 to 29.2 ms, and 26.7 to 27.3 ms with upstream. Writing took 108 to 114 ms, and 101 to 105 ms with upstream.
  - Reading the differences with 3.5.1 in the validation code didn't show a cause. Apart from style, they are bug fixes and upstream's own changes.
  - The writer allocated 352 bytes more for each row. `GetAttributes` explains 288 of them, see section 4. The other 64 aren't explained. They may be the enumerator of the list, which .NET can sometimes keep off the heap. [#2174] should remove both, but that may not be all of the extra time.
  - Find out whether it comes from this fork or from the 40 commits that upstream made after 3.5.1. To do that, compare with a build of `431ab05c`, which is in the history here. `nuget.config` blocks packages that nuget.org hasn't signed, so reference the built assemblies and not a package.
  - If it comes from this fork, look at what changes the compiled code: the newer compiler, one assembly instead of two, and Squash. Removing the `Squash` package reference from `OfficeOpenXml.csproj` leaves that step out.
  - One use was faster, also without a known cause: reading a Word document as the first thing in a new process took 3% less time.
- [ ] **Performance on net472.** All comparisons with upstream used net10.0. `docs/Differences.md` names two reasons why net472 can be different. The benchmarks project only targets net11.0, so it needs net472 as well.
- [ ] **An async reader ([#2075], [#1910]).** Neither can be ported. [#2075] still loads leaf elements synchronously, so it can block on a slow stream, and [#1910] is an unfinished draft. Needs its own design, if anyone needs it.
- [ ] **Why the whole generator gained less than its stages.** Low priority, because it only affects building this repository. `302ae0aa` made the stages about 34 ms faster together, but a full run only 16 ms (from 196 to 181 ms). It may be garbage collection. Those were measured on .NET 10 with an older compiler, so measure both versions again: `--filter "*Generator*"`.

## 6. Dependencies

Dependabot is paused here, so these don't arrive on their own.

- [ ] Roslyn packages ([#2162]) and the 11.0.0 versions of the .NET libraries ([#2158]). Check that the generator still loads in the compilers it has to support.
- [ ] Svg 3.4.8 ([#2127]) and ObjectLayoutInspector 0.2.0 ([#2071]).
- [ ] Optional: run `ObjectSizeTests` on net472 as well ([#2151]).
- [ ] BenchmarkDotNet 0.16.0, once it is released. The benchmarks use preview 2, which they need for .NET 11. Then check whether `OfficeOpenXml.Benchmarks.csproj` still needs its reference to `Microsoft.Bcl.AsyncInterfaces`.
- [ ] Turn Dependabot back on. It was only paused until the fork had settled.
  - Remove the two `open-pull-requests-limit: 0` lines from `.github/dependabot.yml`, and the parts for things that are no longer here: `github/gh-aw-actions`, `coverlet.*`, `Microsoft.NET.Test.Sdk` and `Microsoft.Testing.Extensions.*`.
  - Turn on Dependabot security updates in the settings of the repository.
  - It may skip the versions in the five pull requests that were closed on 2026-12-24, until there are newer ones.

## 7. Release and other packages

Do these in order.

- [ ] **Check the name.** Nobody has looked into whether Microsoft has a claim on `OfficeOpenXml`, which is close to "Office Open XML", the name of the file formats. The package ID was still free on 2026-12-25. That EPPlus uses the same namespace is known and accepted.
- [ ] **Set up publishing.** Without this, the `publish` job in `build.yml` fails.
  - On GitHub, add an environment named `nuget` that only accepts tags, and a ruleset for all tags that only lets admins create, move or delete them. [OpenXmlKit](https://github.com/Papyrine/OpenXmlKit) has both, so copy its settings. This repository had neither on 2026-12-25. Don't skip the environment: GitHub creates a missing one when the job runs, without the limit to tags.
  - On nuget.org, add a trusted publishing policy for this repository, `build.yml` and the `nuget` environment. The job logs in as `SimonCropp`, so only the owner of that account can do this.
  - Replace `changelog.md`. It is still Microsoft's and ends at 3.4.1, and the whole file becomes the release notes of the package, in `OfficeOpenXml.csproj`.
- [ ] **Publish 1.0.0.** Decide on the breaking changes first: section 1, [#1906] and [#1941].
  - Pushing the tag `1.0.0` publishes it. See the CI section of [claude.md](claude.md).
  - Afterwards, set `PackageValidationBaselineVersion` in `src/OfficeOpenXml/OfficeOpenXml.csproj`, and remove "It is not on NuGet yet" from `readme.md`. The upgrade guide links to that section.
- [ ] **Release `Verify.OfficeOpenXml`.** The packages below use `Verify.OpenXml` in their tests, and it only accepts documents from `DocumentFormat.OpenXml`. The version for this library is finished, in the repository VerifyTests/Verify.OfficeOpenXml, which isn't public yet.
  - It references `OfficeOpenXml` 1.0.0, so its build fails until that is on NuGet (`NU1101`). All its tests passed with a local build of this library.
  - Once 1.0.0 is published, run its Build workflow again, make the repository public, and release it.
  - It is a copy of [Verify.OpenXml](https://github.com/VerifyTests/Verify.OpenXml) 2.2.3, so a fix in one is usually needed in the other.
- [ ] **Move the packages that use OpenXmlKit**, by following [the guide](docs/UpgradeFromOpenXmlKit.md). They have to go in this order, because each uses the ones before it. All use OpenXmlKit 1.2.0 and `DocumentFormat.OpenXml` 3.5.1.
  1. [OpenXmlHtml](https://github.com/Papyrine/OpenXmlHtml). The library compiled in a trial, after also renaming `WXmlChars`. Its tests weren't run.
  2. [Excelsior](https://github.com/Papyrine/Excelsior). Not tried yet.
  3. [Parchment](https://github.com/Papyrine/Parchment). Not tried yet.

  Until a package has moved, apps that use it together with this library have to pass documents between them as bytes, because the types are different.
- [ ] **Decide what happens to OpenXmlKit.** Suggested: once those packages have moved, deprecate it on NuGet with `OfficeOpenXml` as the replacement, and link to the guide from its readme.

## 8. Cleanup and CI

- [ ] **Run the benchmarks workflow once.** It last ran on 2026-12-23, before the move to .NET 11 and BenchmarkDotNet's preview. It runs every benchmark, which now includes the ones for the generator and the comparison with upstream, so check that it stays below GitHub's limit of 6 hours. If not, give the workflow a filter.
- [ ] **Test the built package.** The tests use the project, so CI doesn't notice when something is wrong with the package itself. These were only checked by hand: using it from apps on net10.0 and net472, using it next to `DocumentFormat.OpenXml`, and `OfficeOpenXmlAliases`, which comes from an MSBuild file in the package.
- [ ] **Sort by ordinal in the generator.** `QName.CompareTo` and most calls to `OrderBy` compare text by the culture of the computer. In Danish, `aa` sorts after `z`, so `src/generated/` could come out in another order there, and CI would fail. This wasn't tried with a whole build. The change may reorder the generated files once.
- [ ] **An error that never appears.** The generator should report `OOX3000`, "Malformed data file", but only `NamespaceGenerator.WriteNamespaces` does, and invalid JSON throws before that. The build then only shows the warning `CS8785`. Report it wherever the data files are read, or remove it. `MalformedDataTests` checks what happens now.
- [ ] **Remove code that nothing uses.** All of it is internal and came from upstream:
  - `Builder/SchemaTrackingExtensions.cs` and `Features/ISchemaTrackingFeature.cs`
  - `Validation/Semantic/ParentTypeConstraint.cs`
  - `GetPackageFactories` and the option `OfficeOpenXml_Generator_Factories` in the generator
- [ ] **Three skipped tests expect the wrong result.** They are in `src/OfficeOpenXml.Tests/OpenXmlDomTest/MarkupCompatibilityTest.cs`, and were already skipped upstream. All three still failed on 2026-12-25 on net10.0, but the library seems to be right each time:
  - `Preserve_Ignored_UnknownElement_Wildcard_O12Mode` opens the document with `NoProcess`, and still expects an attribute to be removed.
  - `Validate_Preserve_Ignored_UnknownElement_Wildcard` uses `*` without a prefix in `PreserveElements` and `PreserveAttributes`. The validator reports both. It only accepts names with a prefix, so check in part 3 of ECMA-376 that this is correct.
  - `Validate_MultipleChoice_OneFallback_UnPrefixedMCAttributes` puts an `Ignorable` without a prefix and an unknown element in an `AlternateContent`. The validator reports both, with `MC_ErrorOnUnprefixedAttributeName` and `Sch_InvalidElementContentExpectingComplex`. It no longer fails with the exception that the skip message mentions.
  - Suggested: expect these results, and stop skipping the tests.
- [ ] Optional: add `.github/FUNDING.yml`, as in the other Papyrine repositories.

## Reviewed, nothing to do

- Already here: [#2164], [#2168], [#2172], [#2176], [#2177], [#2178].
- [#2076] adds cancellation tokens that are only checked once, before opening.
- [#1959] is a prototype for a single element.
- Closed upstream, but already here: [#2171] is in `d9b2f3e2`, and [#2058] became `OfficeOpenXml.Streaming`.
- A write-only mode for `Create`, like the one in [#2058], would gain little over streaming. Writing 10,000 rows of 10 cells took 50 ms with streaming and 54 ms with the normal API, although streaming allocated 8.5 MB and not 21.6 MB. Measured before `d9b2f3e2`.
- Faster XML writing: writing a worksheet's elements took about as long as copying the same XML with .NET's own `XmlReader` and `XmlWriter`.
- Upstream's own build, CI and versions: [#2059], [#2105], [#2124], [#2135], [#2136], [#2137], [#2138], [#2161], [#2170].

## Reproductions

Each snippet shows one bug and runs on its own. Put the first block and one snippet in a file named `repro.cs`, replace `C:/Code/OfficeOpenXml` with the path of the clone in both places, and run `dotnet run repro.cs`. Keep the file outside the repository, or its build settings apply.

The comments at the end say what the snippet prints now, and what it should print.

```cs
#:project C:/Code/OfficeOpenXml/src/OfficeOpenXml/OfficeOpenXml.csproj
#:property Nullable=disable
using System.Diagnostics;
using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;
using A = OfficeOpenXml.Drawing;
using P = OfficeOpenXml.Presentation;
using S = OfficeOpenXml.Spreadsheet;
using W14 = OfficeOpenXml.Office2010.Word;

const string assets = "C:/Code/OfficeOpenXml/src/OfficeOpenXml.Tests.Assets/assets";
```

### Attributes lost when processing markup compatibility

```cs
var ligatures = new W14.Ligatures
{
    Val = W14.LigaturesValues.StandardContextual
};
var document = new Document(new Body(new Paragraph(new Run(new RunProperties(ligatures), new Text("x")))))
{
    MCAttributes = new()
    {
        Ignorable = "w14"
    }
};
document.AddNamespaceDeclaration("w14", ligatures.NamespaceUri);

var stream = new MemoryStream();
using (var word = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
{
    word.AddMainDocumentPart().Document = document;
}

// Office2010 works
var settings = new OpenSettings
{
    MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013)
};
using (var word = WordprocessingDocument.Open(stream, true, settings))
{
    word.Save();
}

using (var word = WordprocessingDocument.Open(stream, false))
{
    var saved = word.MainDocumentPart.Document.Descendants<W14.Ligatures>().Single();
    Console.WriteLine(saved.Val?.InnerText ?? "lost");
}
// Now: lost
// Should be: standardContextual
```

### Strict files corrupted after deleting a part

```cs
const string path = $"{assets}/TestDataStorage/O14ISOStrict/Excel/2D Rotation-O12-XL-OartEffects.xlsx";

// Without reading anything
var stream = new MemoryStream();
stream.Write(File.ReadAllBytes(path));
using (SpreadsheetDocument.Open(stream, true))
{
}

using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
using (var reader = new StreamReader(zip.GetEntry("_rels/.rels").Open()))
{
    Console.WriteLine(reader.ReadToEnd().Contains("purl.oclc.org"));
}

// Deleting a worksheet
stream = new();
stream.Write(File.ReadAllBytes(path));
using (var excel = SpreadsheetDocument.Open(stream, true))
{
    var workbook = excel.WorkbookPart;
    var sheet = workbook.WorksheetParts.Last();
    var id = workbook.GetIdOfPart(sheet);
    workbook.Workbook.Descendants<S.Sheet>().Single(_ => _.Id == id).Remove();
    workbook.DeletePart(sheet);
}

using (var excel = SpreadsheetDocument.Open(stream, false))
{
    Console.WriteLine(excel.WorkbookPart.WorksheetParts.Count());
}
// Now: True
// Now: throws InvalidOperationException
// Should be: False
// Should be: 2
```

### Comparing elements

```cs
const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const string x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
var comparer = OpenXmlElementComparers.Default;

OpenXmlElement Unknown(string name, string text) =>
    new Body($"<w:body xmlns:w='{w}'><x:{name} xmlns:x='urn:x'>{text}</x:{name}></w:body>").FirstChild;
Console.WriteLine(comparer.Equals(Unknown("a", "1"), Unknown("b", "1")));
Console.WriteLine(comparer.Equals(Unknown("a", "1"), Unknown("a", "2")));

OpenXmlElement Selection() =>
    new S.SheetView($"<x:sheetView xmlns:x='{x}'><x:selection sqref='A1 B2'/></x:sheetView>").FirstChild;
Console.WriteLine(comparer.Equals(Selection(), Selection()));

OpenXmlElement Tab() =>
    new Tabs($"<w:tabs xmlns:w='{w}'><w:tab w:pos='bad'/></w:tabs>").FirstChild;
Console.WriteLine(comparer.Equals(Tab(), Tab()));
// Now: True
// Now: True
// Now: False
// Now: throws FormatException
// Should be: False
// Should be: False
// Should be: True
// Should be: True
```

### Percentages

```cs
using var word = WordprocessingDocument.Open($"{assets}/TestFiles/Strict01.docx", false);
var value = word.MainDocumentPart.ThemePart.Theme.Descendants<A.Tint>().First().Val;
Console.WriteLine(value.InnerText.EndsWith('%'));
Console.WriteLine(value.HasValue);
Console.WriteLine(value.Value);
// Now: True
// Now: False
// Now: throws FormatException
// Should be: True
// Should be: True
// Should be: the percentage times 1000, so 50% is 50000
```

### Macros kept by ChangeDocumentType

```cs
var stream = new MemoryStream();
using (var word = WordprocessingDocument.Create(stream, WordprocessingDocumentType.MacroEnabledDocument))
{
    var main = word.AddMainDocumentPart();
    main.Document = new(new Body());
    main.AddNewPart<VbaProjectPart>().FeedData(new MemoryStream([1, 2, 3]));
}

using (var word = WordprocessingDocument.Open(stream, true))
{
    word.ChangeDocumentType(WordprocessingDocumentType.Document);
    Console.WriteLine(word.MainDocumentPart.VbaProjectPart != null);
    word.DeletePartsRecursivelyOfType<VbaProjectPart>();
}

// The part is gone here, but its content type isn't
using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
using (var reader = new StreamReader(zip.GetEntry("[Content_Types].xml").Open()))
{
    Console.WriteLine(reader.ReadToEnd().Contains("vbaProject"));
}

stream = new();
using (var excel = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.MacroEnabledWorkbook))
{
    var workbook = excel.AddWorkbookPart();
    workbook.Workbook = new(new S.Sheets());
    workbook.AddNewPart<VbaProjectPart>().FeedData(new MemoryStream([1, 2, 3]));
    excel.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
    Console.WriteLine(excel.WorkbookPart.VbaProjectPart != null);
}

stream = new();
using (var powerPoint = PresentationDocument.Create(stream, PresentationDocumentType.MacroEnabledPresentation))
{
    var presentation = powerPoint.AddPresentationPart();
    presentation.Presentation = new();
    presentation.AddNewPart<VbaProjectPart>().FeedData(new MemoryStream([1, 2, 3]));
    powerPoint.ChangeDocumentType(PresentationDocumentType.Presentation);
    Console.WriteLine(powerPoint.PresentationPart.VbaProjectPart != null);
}
// Now: True
// Now: True
// Now: True
// Now: True
// Should be: False, four times. The second depends on the investigation of the content type.
```

### Missing rels content type

```cs
var stream = new MemoryStream();
using (var word = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
{
    word.AddMainDocumentPart().Document = new(new Body());
}

using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
{
    string types;
    using (var reader = new StreamReader(zip.GetEntry("[Content_Types].xml").Open()))
    {
        types = reader.ReadToEnd();
    }

    zip.GetEntry("[Content_Types].xml").Delete();
    using var writer = new StreamWriter(zip.CreateEntry("[Content_Types].xml").Open());
    writer.Write(Regex.Replace(types, "<Default Extension=\"rels\"[^>]*/>", ""));
}

using (var word = WordprocessingDocument.Open(stream, false))
{
    Console.WriteLine(word.MainDocumentPart == null);
}
// Now: True
// Should be: throws OpenXmlPackageException
```

### A root element ignores its own prefix

```cs
var sheet = new S.Worksheet(new S.SheetData());
sheet.AddNamespaceDeclaration("main", sheet.NamespaceUri);
Console.WriteLine(Regex.Replace(sheet.OuterXml, " xmlns:[^>]*", ""));
// Now: <x:worksheet><main:sheetData /></x:worksheet>
// Should be: <main:worksheet><main:sheetData /></main:worksheet>
```

### Edits to list values are lost

```cs
var stream = new MemoryStream();
using (var excel = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
{
    var workbook = excel.AddWorkbookPart();
    workbook.Workbook = new(new S.Sheets());
    using var writer = new StreamWriter(workbook.AddNewPart<WorksheetPart>().GetStream(FileMode.Create));
    writer.Write(
        """
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetViews><sheetView workbookViewId="0"><selection sqref="A1 B2"/></sheetView></sheetViews>
          <sheetData/>
        </worksheet>
        """);
}

ListValue<StringValue> Cells(SpreadsheetDocument excel) =>
    excel.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<S.Selection>().Single().SequenceOfReferences;

string Content()
{
    using var excel = SpreadsheetDocument.Open(stream, false);
    using var reader = new StreamReader(excel.WorkbookPart.WorksheetParts.Single().GetStream());
    return reader.ReadToEnd();
}

// Editing an item. It works without reading HasValue.
using (var excel = SpreadsheetDocument.Open(stream, true))
{
    var cells = Cells(excel);
    if (cells.HasValue)
    {
        cells.Items.First().Value = "C3";
    }
}

Console.WriteLine(Content().Contains("C3 B2"));

// Only reading the items
var before = Content();
using (var excel = SpreadsheetDocument.Open(stream, true))
{
    Console.WriteLine(Cells(excel).Items.Count);
}

Console.WriteLine(Content() == before);
// Now: False
// Now: 2
// Now: False
// Should be: True
// Should be: 2
// Should be: True
```

### Excel filters that mix values and dates

```cs
var filters = new S.Filters(
    new S.Filter
    {
        Val = "a"
    },
    new S.DateGroupItem
    {
        Year = 2020,
        DateTimeGrouping = S.DateTimeGroupingValues.Year
    });
foreach (var error in new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(filters))
{
    Console.WriteLine(error.Id);
}
// Now: Sch_UnexpectedElementContentExpectingComplex
// Should be: nothing
```

### PowerPoint equations

```cs
var paragraph = new A.Paragraph(
    """
    <a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>
        </m:oMathPara>
      </a14:m>
    </a:p>
    """);
foreach (var error in new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(paragraph))
{
    Console.WriteLine(error.Id);
}

Console.WriteLine(paragraph.CloneNode(true).OuterXml.Contains("oMathPara"));
// Now: Sch_InvalidChildinLeafElement
// Now: False
// Should be: True, with no error
```

### IDs of PowerPoint table rows

```cs
var row = new A.TableRow(
    """
    <a:tr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" h="1">
      <a:extLst>
        <a:ext uri="{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}">
          <a16:rowId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="5"/>
        </a:ext>
      </a:extLst>
    </a:tr>
    """);
Console.WriteLine(row.Descendants().Last().GetType().Name);
// Now: OpenXmlUnknownElement
// Should be: the name of a new generated class
```

### A rule for bottom cell margins never runs

```cs
var margins = new TableCellMarginDefault(new BottomMargin());
Console.WriteLine(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(margins).Count());
// Now: 0
// Should be: 2, or still 0 if the rules are left out
```

### Room for every attribute

```cs
var row = new S.Row
{
    RowIndex = 1
};

// The first call allocates more
row.GetAttributes();
var before = GC.GetAllocatedBytesForCurrentThread();
row.GetAttributes();
Console.WriteLine(GC.GetAllocatedBytesForCurrentThread() - before);
// Now: 472
// Should be: at most 184, as in 3.5.1
```

### Invalid XML characters

```cs
using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
word.AddMainDocumentPart().Document = new(new Body(new Paragraph(new Run(new Text("a\u0002b")))));
word.Save();
Console.WriteLine("saved");
// Now: throws ArgumentException
// Should be: depends on the decision
```

### Default namespaces

```cs
var stream = new MemoryStream();
using (var excel = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
{
    using var writer = new StreamWriter(excel.AddWorkbookPart().GetStream(FileMode.Create));
    writer.Write("<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheets/></workbook>");
}

using (var excel = SpreadsheetDocument.Open(stream, true))
{
    excel.WorkbookPart.Workbook.Save();
    using var reader = new StreamReader(excel.WorkbookPart.GetStream());
    Console.WriteLine(Regex.Match(reader.ReadToEnd(), "<[^?> ]*workbook").Value);
}
// Now: <x:workbook
// Should be: depends on the decision
```

### Child properties are still slow with many children

```cs
var paragraph = new Paragraph(Enumerable.Range(0, 256).Select(_ => new Run()));
var withProperties = new Paragraph(Enumerable.Range(0, 256).Select(_ => new Run()));

// The first rounds are slower, because the code isn't optimized yet
for (var round = 0; round < 12; round++)
{
    var start = Stopwatch.GetTimestamp();
    for (var index = 0; index < 20_000; index++)
    {
        _ = paragraph.ParagraphProperties;
    }

    var read = Stopwatch.GetElapsedTime(start).TotalMicroseconds / 20_000;

    start = Stopwatch.GetTimestamp();
    for (var index = 0; index < 1_000; index++)
    {
        withProperties.ParagraphProperties = new();
    }

    var set = Stopwatch.GetElapsedTime(start).TotalMicroseconds / 1_000;
    Console.WriteLine($"read {read:N2} us, set {set:N1} us");
}
// Run it with "dotnet run -c Release repro.cs". The times are in the investigation.
```

## Reviewed commits

The last commit of each pull request with something left to do. If one has newer commits, look at what they change first.

| Pull request | Commit |
|---|---|
| [#1860] | `0585a6ba` |
| [#1906] | `e0eb6a4f` |
| [#1910] | `e2d7badc` |
| [#1941] | `d317f61f` |
| [#2039] | `b460faee` |
| [#2042] | `77a5b309` |
| [#2064] | `318fadb0` |
| [#2065] | `4e64b7eb` |
| [#2071] | `ce2b8917` |
| [#2074] | `84dad9ce` |
| [#2075] | `7aa9cc01` |
| [#2090] | `34b806e1` |
| [#2094] | `bb603858` |
| [#2127] | `ffa44640` |
| [#2146] | `5aeb307c` |
| [#2148] | `321b2be8` |
| [#2149] | `40a4c53e` |
| [#2150] | `f5c01f40` |
| [#2151] | `0d74d1bc` |
| [#2156] | `a3458988` |
| [#2158] | `84974905` |
| [#2160] | `5b96d48e` |
| [#2162] | `36c6772f` |
| [#2167] | `753379ee` |
| [#2169] | `62058e0e` |
| [#2173] | `056d309f` |
| [#2174] | `60855427` |
| [#2175] | `8607be11` |
| [#2179] | `ea747cb2` |
| [#2180] | `bb81df48` |
| [#2181] | `da521db6` |

[#1844]: https://github.com/dotnet/Open-XML-SDK/pull/1844
[#1860]: https://github.com/dotnet/Open-XML-SDK/pull/1860
[#1906]: https://github.com/dotnet/Open-XML-SDK/pull/1906
[#1910]: https://github.com/dotnet/Open-XML-SDK/pull/1910
[#1941]: https://github.com/dotnet/Open-XML-SDK/pull/1941
[#1959]: https://github.com/dotnet/Open-XML-SDK/pull/1959
[#2039]: https://github.com/dotnet/Open-XML-SDK/pull/2039
[#2042]: https://github.com/dotnet/Open-XML-SDK/pull/2042
[#2045]: https://github.com/dotnet/Open-XML-SDK/pull/2045
[#2058]: https://github.com/dotnet/Open-XML-SDK/pull/2058
[#2059]: https://github.com/dotnet/Open-XML-SDK/pull/2059
[#2064]: https://github.com/dotnet/Open-XML-SDK/pull/2064
[#2065]: https://github.com/dotnet/Open-XML-SDK/pull/2065
[#2071]: https://github.com/dotnet/Open-XML-SDK/pull/2071
[#2074]: https://github.com/dotnet/Open-XML-SDK/pull/2074
[#2075]: https://github.com/dotnet/Open-XML-SDK/pull/2075
[#2076]: https://github.com/dotnet/Open-XML-SDK/pull/2076
[#2090]: https://github.com/dotnet/Open-XML-SDK/pull/2090
[#2094]: https://github.com/dotnet/Open-XML-SDK/pull/2094
[#2105]: https://github.com/dotnet/Open-XML-SDK/pull/2105
[#2124]: https://github.com/dotnet/Open-XML-SDK/pull/2124
[#2127]: https://github.com/dotnet/Open-XML-SDK/pull/2127
[#2135]: https://github.com/dotnet/Open-XML-SDK/pull/2135
[#2136]: https://github.com/dotnet/Open-XML-SDK/pull/2136
[#2137]: https://github.com/dotnet/Open-XML-SDK/pull/2137
[#2138]: https://github.com/dotnet/Open-XML-SDK/pull/2138
[#2146]: https://github.com/dotnet/Open-XML-SDK/pull/2146
[#2148]: https://github.com/dotnet/Open-XML-SDK/pull/2148
[#2149]: https://github.com/dotnet/Open-XML-SDK/pull/2149
[#2150]: https://github.com/dotnet/Open-XML-SDK/pull/2150
[#2151]: https://github.com/dotnet/Open-XML-SDK/pull/2151
[#2156]: https://github.com/dotnet/Open-XML-SDK/pull/2156
[#2158]: https://github.com/dotnet/Open-XML-SDK/pull/2158
[#2160]: https://github.com/dotnet/Open-XML-SDK/pull/2160
[#2161]: https://github.com/dotnet/Open-XML-SDK/pull/2161
[#2162]: https://github.com/dotnet/Open-XML-SDK/pull/2162
[#2164]: https://github.com/dotnet/Open-XML-SDK/pull/2164
[#2167]: https://github.com/dotnet/Open-XML-SDK/pull/2167
[#2168]: https://github.com/dotnet/Open-XML-SDK/pull/2168
[#2169]: https://github.com/dotnet/Open-XML-SDK/pull/2169
[#2170]: https://github.com/dotnet/Open-XML-SDK/pull/2170
[#2171]: https://github.com/dotnet/Open-XML-SDK/pull/2171
[#2172]: https://github.com/dotnet/Open-XML-SDK/pull/2172
[#2173]: https://github.com/dotnet/Open-XML-SDK/pull/2173
[#2174]: https://github.com/dotnet/Open-XML-SDK/pull/2174
[#2175]: https://github.com/dotnet/Open-XML-SDK/pull/2175
[#2176]: https://github.com/dotnet/Open-XML-SDK/pull/2176
[#2177]: https://github.com/dotnet/Open-XML-SDK/pull/2177
[#2178]: https://github.com/dotnet/Open-XML-SDK/pull/2178
[#2179]: https://github.com/dotnet/Open-XML-SDK/pull/2179
[#2180]: https://github.com/dotnet/Open-XML-SDK/pull/2180
[#2181]: https://github.com/dotnet/Open-XML-SDK/pull/2181
