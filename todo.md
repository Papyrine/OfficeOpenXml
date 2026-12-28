# Todo

What is left to do in this repository. It comes from five places:

- Reviewing the open pull requests of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK/pulls) on 2026-12-24. All 49 were read and compared with this fork, which already has everything on upstream's `main` up to `431ab05c`.
- The work on saving, allocations, streaming and [the guide for upgrading from OpenXmlKit](docs/UpgradeFromOpenXmlKit.md). Items without a pull request number are mostly from that.
- Comparing the speed with upstream's package, and the earlier work on the generator, tests, CI and releases. These items were added later on 2026-12-25 and checked with commit `9e17832d`.
- Opening every test document and reading all of it, on 2026-12-25 with commit `d5444535`. That gave four of the items in section 5. It also led to the bugs with link targets that aren't URIs, which are fixed except for the case in section 2. `EveryDocumentTests` in `src/OfficeOpenXml.Tests` now does that reading as a test, and its snapshot lists what couldn't be read.
- Profiling the test suite of [Morph](https://github.com/Papyrine/Morph), which uses this library, on 2026-12-28. That gave the items in section 4, and those that name it in sections 5, 6 and 8. The code that they name was checked with commit `5e70a44a`.

The bugs in section 3 were reproduced again on 2026-12-25 with commit `e55d85a5`, on net10.0 and net472 unless an item says otherwise. The upstream pull requests themselves were not run, so their speed and memory numbers are their authors' claims.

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

- [ ] **Invalid XML characters ([#2064]).** Saving text that contains one, such as `\u0002`, throws an `ArgumentException`. Should saving remove them by default, only when asked, or not at all? Suggested: by default, using the existing `XmlChars` and not the pull request's own sanitizer. The downside is that characters disappear without an error. Decide before 1.0.0, because it changes what saving does.
- [ ] **Default namespaces ([#2180]).** Saving `<workbook xmlns="...">` turns it into `<x:workbook xmlns:x="...">`. Should `OpenSettings.PreserveDefaultNamespace` be added, and should it be on by default? Matters less than it did, because parts that weren't changed now keep their exact content. Suggested: decide before 1.0.0, if it would be on by default. The work in section 4 that changed the same code is done, so nothing holds this up. The bug it exposed, a root element that ignored its own prefix, is fixed and didn't need this decision.
- [ ] **Breaking schema changes.** Take [#1906], [#1941] and [#1860] before 1.0.0, or not at all? Suggested: take all three, in that order. [#1906] is well defined, [#1941] loses equations but needs the first item of section 5, and nothing is lost without [#1860].
- [ ] **Offer fixes to upstream.** Upstream still has the bugs that `docs/Differences.md` lists as fixed here. Should they be reported, or sent as pull requests? Suggested: start with the lost text of comments (`780e4400`) and the lost edits to list values, because both lose data without an error. `docs/Differences.md` links the commit of each. A search on 2026-12-25 found no issue or pull request for those two, or for the crash in `HexBinaryValue.Create`. The other fixes weren't searched for.

## 2. Bug fixes

[docs/Differences.md](docs/Differences.md) lists the fixes with their commits, and section 5 has what they left open. One case of a fixed bug is left, found on 2026-12-25.

- [ ] **A clone with an older compatibility level gets made-up link targets.** Lowest priority. When a relationship has a target that can't be read as a URI, such as `mailto:one@`, the library replaces it with `rewritten://` and a GUID while the document is open, and puts it back before the document is written. `Clone` with `CompatibilityLevel.Version_2_20` in its `OpenSettings` writes the made-up address to the clone, where it stays. Only checked on net10.0, with commit `d5ca3f2c`.
  - A package with that level doesn't replace such targets: `UseDefaultBehaviorAndLockBuilder` in `Builder/OpenXmlPackageBuilderExtensions.cs` only calls `EnableUriHandling` from 3.0. It can't open a document that has one either, which throws an `OpenXmlPackageException`. So the clone can't be given the target while it is open.
  - Throwing when such a link is added to it may be the answer. `Created` in `Packaging/PackageUriHandlingExtensions.cs` is where a package that does replace them is told about a replaced target that it is given.
  - The replacing happens on .NET Framework too: the tests in `src/OfficeOpenXml.Tests/MalformedUriTargetTests.cs` failed on net472 before the fix, as on net10.0.

## 3. Schema fixes

`data/` has to stay the same as upstream's, so these can't be ported as edits to it. Add each to `SchemaCorrections` in `src/OfficeOpenXml.Generator.Models`, as the one for the filters of Excel:

- A correction first checks that the data is still wrong in the way it expects, and throws when it isn't. That fails the build, so it is noticed when upstream fixes the data.
- It only changes the schema files. [#1860] also needs a class name from `data/typed`, which `SchemaCorrections` can't give yet.
- After changing the generator, build and commit `src/generated/` and the `*.verified.json` files.
- Check with the Office application what it reads and writes, where there is one to check with. For the filters, Microsoft's notes on the standard say that Excel wants values or dates, but Excel 16.0 reads and writes both in one list.

- [ ] **PowerPoint equations ([#1941]).** `a14:m` is generated without children. Cloning it drops the equation (only checked on net10.0), and validating reports `Sch_InvalidChildinLeafElement`.
  - The pull request only allows `m:oMath`, but the document in [the bug report](https://github.com/dotnet/Open-XML-SDK/issues/1033) has `m:oMathPara`. Allow both, once section 5 confirms it.
  - Changes the base class of `TextMath`, so it is breaking after 1.0.0.
- [ ] **Remove obsolete chart properties ([#1906]).** `pictureOptions` and `bubble3D` were removed from five chart series types in Office 2013. Also remove their entries from `DataModelWriterExtensions`. Breaking after 1.0.0.
- [ ] **IDs of PowerPoint table rows and columns ([#1860]).** `a16:rowId` and `a16:colId` load as `OpenXmlUnknownElement`. Lowest priority, because nothing is lost. It also changes `data/typed`, so that needs correcting too.
- [ ] **A rule for bottom cell margins never runs.** Lowest priority. Seven rules are generated with the `@` still in the name, such as `new AttributeCannotOmitConstraint(builder.CreateQName("@w:type"))`, so they don't find the attribute and report nothing. They come from the five tests in `data/schematrons.json` that are only an attribute name.
  - Only `BottomMargin` is affected: a missing `w:type` or `w:w` isn't reported (only checked on net10.0). `BottomBorder` gets the same two rules, but doesn't have those attributes. The three for hyperlinks have the wrong name as well, `@a:id` and not `@r:id`, but a missing `r:id` is already reported by another rule.
  - The other margins don't have such a rule, so it may be better to leave them out in `SchematronCorrections` than to fix them. A fix makes some documents fail that pass today.

None of the test documents has `a14:m`, `a16:rowId` or `a16:colId`, so each needs a new one.

## 4. Performance

`docs/Differences.md` has the results of the `Scenarios` benchmarks at `d48065f8`, and `docs/Streaming.md` those of the streaming benchmarks.

These are from a profile of Morph's test suite in its test container, with version 0.3.0 of this library. The run took about 200 s on 16 cores, and the library kept them busy for about 40 s of that. The times are how much shorter that run could get at most, from the share of the samples in the code that a change removes. No gain is measured, and two runs of the suite differed by up to 7 s, so it can't show them. Measure each with a benchmark. Morph uses the package from NuGet, so it only gets them after a release.

- [ ] **Loading an attribute goes through three structs.** Up to 0.8 s. `TrySetFixedAttribute` in `OpenXmlElement.cs` makes an `ElementMetadataState`, an `AttributeCollection` and an `AttributeEntry` for each attribute, only to set one item of an array. So do the end of `LoadAttributes`, `WriteAttributesTo` and `HasAttributes`. Finding the index and using the array does the same. It mostly helps before the JIT has optimized the code: in a prototype, loading 334 Word documents took 9% less time then, and 2% less afterwards. The prototype didn't run the tests.
- [ ] **Every attribute value is looked up as a namespace.** Up to 0.7 s. `Value` in `XmlConvertingReader.cs` does that for strict documents, where a value can be a namespace, and it hashes the whole text. Check first whether the text can be one.
- [ ] **Validation compares types through a `Nullable`.** Up to 0.7 s. `StartElement?.Metadata.Type != Type` in `TryMatch` of `Validation/Schema/ElementParticle.cs` copies an `OpenXmlSchemaType`, which has four references, for each comparison. Nearly all of the time was in code that the JIT hadn't optimized yet.
- [ ] **Validation gets the text of an error before there is one.** Up to 0.35 s. `NumberValidator` and `StringValidator` in `Framework/Validation` get it from the resources for every value, which takes a lock. `EnumValidator` and `ListValidator` only do so for a value that isn't valid.
- [ ] **Validation creates a delegate for every element.** Not estimated. `ValidatingTraverse` in `Validation/ValidationTraverser.cs` passes `element.LookupNamespace`, which is only used for an element with markup compatibility attributes.
- [ ] **What to call when a document closes is copied for each part.** Up to 0.35 s. `IDisposableFeature.Register` in `Packaging/PackageFeatureCollection.cs` and `PartFeatureCollection.cs` combines delegates, which copies all the earlier ones each time. A list that is called from the end keeps the order.
- [ ] **Each relationships part is read twice.** Up to 0.3 s. `WalkRelationships` in `Packaging/PackageUriHandlingExtensions.cs` loads it into an `XDocument`, to look for targets that can't be read as a URI, and then `System.IO.Packaging` reads it again. An `XmlReader` would do for the first, because few documents have such a target.
- [ ] **Ship the package precompiled (ReadyToRun)?** Up to 3.5 s, but the assembly grows from 9.3 to 24.9 MB, with one for each platform. It only helps until the JIT has optimized the code. Suggested: no, because an app that needs it can publish with `PublishReadyToRun`, which also precompiles the app itself.

How to measure, for the next change:

- On a computer with fast and slow cores, a process can run on either. On an Intel Core Ultra X7 358H the same benchmark took 763 µs in one process and 227 µs in another. In the same run, another benchmark took twice as long with this library as with upstream's, and 41% less time when both ran on the fast cores. Limit the run to the fast ones, by setting the affinity of the PowerShell session that starts it. The processes it starts get the same: `[Diagnostics.Process]::GetCurrentProcess().ProcessorAffinity = 0xF` for the first four.

- Ask the maintainer before starting a run. All of the scenarios take about 45 minutes, and the computer has to be idle. For one change, only run the scenarios that it affects, with `--filter`. Add `--launchCount 1` for a first look in one process.
- Start when the CPU use has been below 10% for half a minute, and log it during the run, for example with `typeperf`. Other builds on the same computer change the results.
- Each scenario runs in three processes. `*-report-full-compressed.json` has the times of each. Only trust a difference that shows in all three, because processes with the same library differed by up to 12%.
- Compare the two libraries within one run. In a second run on the same day, the times of upstream's package were up to 10% higher, and its first use in a new process took a quarter of the time.
- A run that is stopped leaves the folder `src/OfficeOpenXml.Benchmarks/.bdn` behind. Git ignores it, and it can be deleted.
- After a change that the scenarios show, run all of them and update the measurements in `docs/Differences.md`: the tables, the commit and the summary in bold.
- The streaming benchmarks take about 10 minutes: `--filter "*ForwardOnlyBenchmarks*" "*FileSpreadsheetBenchmarks*" "*FileWordBenchmarks*" "*NonSeekableSpreadsheetBenchmarks*" "*NonSeekableWordBenchmarks*" "*WorksheetRowsBenchmarks*"`.

## 5. Investigations

- [ ] **What `a14:m` can contain.** The definition of `CT_TextMath` wasn't found on the web pages of [MS-ODRAWXML](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/). Look in the PDF that they link to, and check a file saved by PowerPoint with an inline equation and one on its own line.
- [ ] **Other elements that are missing children.** Upstream [suspected](https://github.com/dotnet/Open-XML-SDK/issues/1033) that `a14:m` isn't the only one. The test documents can't answer that: 884 of the 888 open, and none of them reports `Sch_InvalidChildinLeafElement` when validated for Microsoft 365 (2026-12-25). Compare the elements without children in `data/schemas` with the schemas that Microsoft publishes instead.
- [ ] **Values of strict documents that can't be read.** Reading every attribute of every test document on 2026-12-25 found 14 that have text but where `HasValue` is false. The snapshot of `EveryDocumentTests` lists them. All are in two strict documents, which Word 2013 and PowerPoint 2010 saved. Each needs a decision like the one for `50%`:
  - Lengths with a unit, where the type is a whole number. `Strict01.docx` has them in 11 attributes: `w:defaultTabStop/@w:val` (`36pt`), all seven of `w:pgMar` (`72pt`), `w:pgSz/@w:w` and `@w:h` (`612pt`), `w:tab/@w:pos` (`467.50pt`) and `w:tblInd/@w:w` (`0pt`). They could be read as twips, as `50%` is read as 1000ths of a percent. The types are `Int32Value`, `UInt32Value` and `Int16Value`.
  - `w:lvlJc/@w:val` with `start` and `end`, 36 times in `Strict01.docx`. `LevelJustificationValues` only has `left`, `center` and `right`. `JustificationValues` has all five.
  - `a:bodyPr/@anchor` with `dist`, in `main_bodyPr_anchor_dist.pptx`. `TextAnchoringTypeValues` only has `t`, `ctr` and `b`, where [the standard](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_ST_TextAnchoringType_topic_ID0ERBOOB.html) also has `just` and `dist`. `a:tcPr/@anchor` has the same type.
  - The two enums need `SchemaCorrections` to add values, which it can't do yet.
- [ ] **Elements that Office writes but that load as `OpenXmlUnknownElement`.** The same scan found 37 kinds, which the snapshot of `EveryDocumentTests` lists with their documents. Most are in documents that are invalid on purpose, or that a beta version of Office saved. These eight look like gaps. For the first five there is a class, but the parent doesn't list it as a child. [#1860] in section 3 is the same kind of gap.
  - `cx:chart` in `a:graphicData`: the kinds of chart that Office 2016 added. In 11 documents, such as `Of16-01.docx`. `c:chart` is listed.
  - `am3d:model3d` in `a:graphicData`: 3D models, in `3dtestdash.pptx` and `3dtestdot.pptx`.
  - `xr:revisionPtr` in `x:workbook`: in 3 documents, such as `MixedFilters.xlsx`, which Excel 16.0 saved.
  - `xcalcf:calcFeatures` in the `x:ext` of a workbook: in `missingcalcchainpart.xlsx`.
  - `w14:ligatures` in the `w:rPr` of `w:rPrDefault`: in `HelloWorld.docx`, which Word 16.0 saved. The `w:rPr` of a run lists it.
  - `wp:wsp` in `a:graphicData`: Word 2013 saves the shapes of a strict document in the namespace of `wp`, and those of other documents as `wps:wsp`. 13 in `Strict01.docx`.
  - `xlrd2:filterColumn` in the `x:ext` of `x:filterColumn`: Excel 16.0 writes it when a column is filtered by a value and a year through its object model. No test document has it.
  - Smart tags: `w:smartTag` in 22 documents, with `w:smartTagType` and `w:doNotEmbedSmartTags` in `w:settings`. Validation also reports them as invalid children, for every version. Not checked whether upstream left them out on purpose.

  Not checked for any of them: what the schemas say, and whether upstream has an issue for it.
- [ ] **A content types file without `Types`.** `ProjectStatusReport_TP10094814.xltx` in the test documents has one. Opening it throws an `XmlException` from `System.IO.Packaging`, not an `OpenXmlPackageException`. Decide whether to wrap it.
- [ ] **A new document that can't be read after `Save` on .NET Framework.** On net472, after `SpreadsheetDocument.Create` on a `MemoryStream`, adding a workbook and a sheet and calling `Save`, the bytes of the stream aren't a package that can be read: `Package.Open` on a copy of them throws a `FileFormatException`, "Compressed part has inconsistent data length", when a relationships part is read. After closing the document they can be read. A document that was opened from a stream can be read after `Save`, and on net10.0 both can. Seen on 2026-12-25 while testing the link targets, with the library before and after that fix. Not checked: whether upstream's package does the same, which part of saving leaves the stream like that, and whether a file is affected too.
- [ ] **A missing part only throws the first time.** Lowest priority. `missingcalcchainpart.xlsx` in the test documents has a relationship to `/xl/calcChain.xml`, which isn't in the package. Reading a root element loads all the parts first, so the first read throws an `InvalidOperationException` that names the missing part, whichever part is read. A second read of the same root element works. That is why the snapshot of `EveryDocumentTests` blames `/docMetadata/LabelInfo.xml` for it. Checked on net10.0 on 2026-12-25.
  - `StrictNamespaceFeature` in `Features/StrictNamespaceExtensions.cs` forgets its package before it loads the parts, so it only tries once. Upstream's code at `431ab05c` is written the same way. It wasn't run.
  - The workbook has its nine other parts afterwards. The missing one is the last relationship in the file, so that doesn't show whether relationships after a missing one are kept.
  - Decide whether every read should throw, or none. `IgnoreCalculationChainPartRelationship` is there for this one part.
- [ ] **Leftover content types of macros.** After `ChangeDocumentType` from docm to docx, `[Content_Types].xml` still has `vbaProject` as the default for `bin`, and the macro-enabled type of the main part as the default for `xml`. No part has those types any more. Find out whether Office or virus scanners object to a docx that has them. If they do, find a way to remove them, because `System.IO.Packaging` has no API for that. `DocumentTests.ContentTypesOfMacrosStayDeclared` in `src/OfficeOpenXml.Tests/Packaging` checks what happens now.
- [ ] **What else to delete with the macros.** `ChangeDocumentType` to a type without macros only deletes the `VbaProjectPart`, and its `VbaDataPart` with it. Check whether `CustomizationPart`, the attached toolbars and Excel's macro sheets are allowed in documents without macros. Upstream's [#2039] also deletes the `CustomizationPart`.
- [ ] **Relationships without a content type that are still ignored.** Opening throws when `[Content_Types].xml` gives `/_rels/.rels` no content type. `IgnoresRelationships` in `Features/StreamPackageFeature.cs` only reads the archive a second time when the package doesn't know that part, so the check costs nothing for other files. Two cases are left, and both still open without an error:
  - The relationships of a part, such as `word/_rels/document.xml.rels`, when only those of the package are declared with an `Override`. The main part is found, but the parts it refers to are not, and saving loses them. Finding this needs the names of all entries in the archive on every open, so measure what a second read of them costs first.
  - A stream that can't seek, because the archive can't be read a second time. `MainDocumentPart` is null as before.
- [ ] **Child properties are still slow with many children.** They no longer allocate for each child, but version 2.10.1 was still much faster. Measured once with `ParagraphProperties` of a paragraph with 256 runs, on .NET 10:

  | | 2.10.1 | 3.5.1 | This fork |
  |---|--:|--:|--:|
  | Read, when there is none | 0.04 µs | 4 µs | 1.7 µs |
  | Set | 0.5 µs | 700 µs | 55 µs |

  - Setting searches the list of allowed children for each existing child. [Issue 2163](https://github.com/dotnet/Open-XML-SDK/issues/2163) has two ideas: a dictionary in `CompiledParticle.Find`, and one pass over the children in `ParticleCollection.Set` where there are now two.
  - Reading compares each child, and gets its metadata through `Features`, in `Framework/Schema/ParticleExtensions.cs`. Measure again, now that elements get their metadata when they are parsed ([#2150]).
- [ ] **Escaping instead of removing.** Excel can store control characters in text as `_x0002_`. Check whether saving could do that where the schema allows it, so that nothing is lost. Relevant to [#2064].
- [ ] **Performance on net472.** All comparisons with upstream used net10.0. `docs/Differences.md` names two reasons why net472 can be different. The benchmarks project only targets net11.0, so it needs net472 as well.
- [ ] **An async reader ([#2075], [#1910]).** Neither can be ported. [#2075] still loads leaf elements synchronously, so it can block on a slow stream, and [#1910] is an unfinished draft. Needs its own design, if anyone needs it.
- [ ] **Why the whole generator gained less than its stages.** Low priority, because it only affects building this repository. `302ae0aa` made the stages about 34 ms faster together, but a full run only 16 ms (from 196 to 181 ms). It may be garbage collection. Those were measured on .NET 10 with an older compiler, so measure both versions again: `--filter "*Generator*"`.

- [ ] **`ElementParticle.TryMatchOnce` looks the wrong way round.** Lowest priority, seen while profiling Morph. In `Validation/Schema/ElementParticle.cs` it reports a match when the types are different, where `TryMatch` below it reports one when they are the same. Nothing was found that calls it on an `ElementParticle`, so it may never run. Not checked: whether upstream has the same. Fix it, or make it throw.

## 6. Dependencies

Dependabot is paused here, so these don't arrive on their own.

- [ ] ProjectDefaults 1.0.196. It turns PGO off for test projects, and server GC on, which `OfficeOpenXml.Tests` already has. With PGO off, the tests took 13.4 and 13.0 s, where it was 19.5 and 15.4 s. The project doesn't need its own `ServerGarbageCollection` then.
- [ ] The 11.0 versions of `Microsoft.Bcl.Memory`, `System.Collections.Immutable` and `System.Text.Json` ([#2158]). Not yet. The generator is built with the last two, so it then asks for version 11.0.0.0 of them, and a compiler only has that when it runs on .NET 11. Tried with 11.0.1 on 2026-12-25:
  - The library still built, because the SDK in `global.json` runs its compiler on .NET 11.
  - The generator tests failed on both frameworks, on net10.0 with `FileNotFoundException: System.Text.Json, Version=11.0.0.0`. They would have to run on net11.0, or reference the packages themselves. They run on net11.0 now, so that is worth trying again.
  - The compiler of Visual Studio 18.13 has `System.Collections.Immutable` 10.0.10, so it couldn't load the generator. That wasn't run: the Build Tools on this computer can't build .NET projects.
  - Rider 2026.3.2 comes with .NET 10.0.15. Not checked which runtime it runs generators on.
- [ ] `Microsoft.CodeAnalysis.CSharp` 5.13.0 and later, once `global.json` asks for an SDK that has that compiler. With SDK 11.0.101, which has 5.12.0, the build fails with `CS9057`.
- [ ] BenchmarkDotNet 0.16.0, once it is released. The benchmarks use preview 2, which they need for .NET 11. Then check whether `OfficeOpenXml.Benchmarks.csproj` still needs its references to `Microsoft.Bcl.AsyncInterfaces` and `Microsoft.CodeAnalysis.CSharp`.
- [ ] Turn Dependabot back on. It was only paused until the fork had settled.
  - Remove the two `open-pull-requests-limit: 0` lines from `.github/dependabot.yml`, and the parts for things that are no longer here: `github/gh-aw-actions`, `coverlet.*`, `Microsoft.NET.Test.Sdk` and `Microsoft.Testing.Extensions.*`.
  - Turn on Dependabot security updates in the settings of the repository.
  - It may skip the versions in the five pull requests that were closed on 2026-12-24, until there are newer ones.
  - It will propose the versions in the first two items of this section, which break the build or the generator tests. Add `ignore` rules for them, or expect those pull requests to fail.

## 7. Release and other packages

Do these in order.

The latest version on NuGet is 0.3.0. 0.1.0, the first, was published on 2026-12-25. Releasing a version is described in the CI section of [claude.md](claude.md).

- [ ] **Publish 1.0.0.** Decide on the breaking changes first: section 1, [#1906], [#1941] and [#1860]. This doesn't have to come before the items below.
  - Set the version in `Directory.Build.props` and add it to `changelog.md`. Pushing the tag `1.0.0` publishes it.
  - Push `main` first and wait for the Build and AOT workflows. The run of the tag builds and tests again before it publishes, but a tag on a commit that fails has to be moved.
  - Afterwards, set `PackageValidationBaselineVersion` in `src/OfficeOpenXml/OfficeOpenXml.csproj`, and change the version in the upgrade guide. Leave it unset until then: with 0.1.0 as the baseline, the breaking changes that 1.0.0 is for would fail the build.
  - A package that was built with 0.x needs a new release if it uses something that 1.0.0 removed or changed.
- [ ] **Make the repository VerifyTests/Verify.OfficeOpenXml public.** `Verify.OfficeOpenXml` 1.0.0 is on NuGet, but its repository is still internal. Parchment uses it in place of `Verify.OpenXml`, which only accepts documents from `DocumentFormat.OpenXml`.
  - It is a copy of [Verify.OpenXml](https://github.com/VerifyTests/Verify.OpenXml) 2.2.3, so a fix in one is usually needed in the other.
- [ ] **Decide what happens to OpenXmlKit.** Suggested: now that Parchment has moved, in 9.0.0, deprecate it on NuGet with `OfficeOpenXml` as the replacement, and link to the guide from its readme.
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
- Upstream's own build, CI and versions: [#2059], [#2105], [#2124], [#2135], [#2136], [#2137], [#2138], [#2161], [#2170].

## Reproductions

Each snippet shows one bug and runs on its own. Put the first block and one snippet in a file named `repro.cs`, replace `C:/Code/OfficeOpenXml` with the path of the clone in both places, and run `dotnet run repro.cs`. Keep the file outside the repository, or its build settings apply.

The comments at the end say what the snippet prints now, and what it should print.

```cs
#:project C:/Code/OfficeOpenXml/src/OfficeOpenXml/OfficeOpenXml.csproj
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

const string assets = "C:/Code/OfficeOpenXml/src/OfficeOpenXml.Tests.Assets/assets";
```

### A clone with an older compatibility level gets made-up link targets

```cs
var source = new MemoryStream();
source.Write(File.ReadAllBytes($"{assets}/TestFiles/malformed_uri.xlsx"));
var clone = new MemoryStream();

using (var document = SpreadsheetDocument.Open(source, true))
{
    var settings = new OpenSettings { CompatibilityLevel = CompatibilityLevel.Version_2_20 };
    document.Clone(clone, true, settings).Dispose();
}

// The target of the link, as it is in the clone
using var zip = new ZipArchive(clone, ZipArchiveMode.Read);
using var reader = new StreamReader(zip.GetEntry("xl/worksheets/_rels/sheet1.xml.rels")!.Open());
var relationship = Regex.Match(reader.ReadToEnd(), "<Relationship [^>]*External[^>]*>").Value;
Console.WriteLine(Regex.Match(relationship, "Target=\"([^\"]*)\"").Groups[1].Value);
// Now: rewritten://1bf19152-91c6-4296-9663-1bd20118b7a6, with another GUID each time
// Should be: mailto:one@, or an exception from Clone
```

### Leftover content types of macros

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
}

// The macros are gone here, but their content types aren't
using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
using (var reader = new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open()))
{
    var contentTypes = reader.ReadToEnd();
    Console.WriteLine(contentTypes.Contains("vbaProject"));
    Console.WriteLine(contentTypes.Contains("macroEnabled"));
}
// Now: True
// Now: True
// Should be: False, twice, if the investigation finds that they do harm.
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
    excel.WorkbookPart!.Workbook!.Save();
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
| [#2064] | `318fadb0` |
| [#2075] | `7aa9cc01` |
| [#2151] | `0d74d1bc` |
| [#2158] | `84974905` |
| [#2180] | `bb81df48` |

[#1844]: https://github.com/dotnet/Open-XML-SDK/pull/1844
[#1860]: https://github.com/dotnet/Open-XML-SDK/pull/1860
[#1906]: https://github.com/dotnet/Open-XML-SDK/pull/1906
[#1910]: https://github.com/dotnet/Open-XML-SDK/pull/1910
[#1941]: https://github.com/dotnet/Open-XML-SDK/pull/1941
[#1959]: https://github.com/dotnet/Open-XML-SDK/pull/1959
[#2039]: https://github.com/dotnet/Open-XML-SDK/pull/2039
[#2042]: https://github.com/dotnet/Open-XML-SDK/pull/2042
[#2058]: https://github.com/dotnet/Open-XML-SDK/pull/2058
[#2059]: https://github.com/dotnet/Open-XML-SDK/pull/2059
[#2064]: https://github.com/dotnet/Open-XML-SDK/pull/2064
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
