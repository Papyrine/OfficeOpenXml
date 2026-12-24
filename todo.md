# Todo

What is left from reviewing the open pull requests of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK/pulls) on 2026-12-24. All 49 were read and compared with this fork, which already has everything on upstream's `main` up to `431ab05c`.

The bugs below were reproduced again on 2026-12-25 with commit `e55d85a5`, on net10.0 and net472 unless an item says otherwise. The upstream pull requests themselves were not run, so their speed and memory numbers are their authors' claims.

For every item:

- Port the code by hand, because the paths, namespaces and code style differ. Upstream's new tests need converting from xunit to TUnit.
- Update [docs/Differences.md](docs/Differences.md) in the same change, then link the commit in a separate commit.

## 1. Decisions

- [ ] **Invalid XML characters ([#2064]).** Saving text that contains one, such as `\u0002`, throws an `ArgumentException`. Should saving remove them by default, only when asked, or not at all? Suggested: by default, using the existing `XmlChars` and not the pull request's own sanitizer. The downside is that characters disappear without an error.
- [ ] **Default namespaces ([#2180]).** Saving `<workbook xmlns="...">` turns it into `<x:workbook xmlns:x="...">`. Should `OpenSettings.PreserveDefaultNamespace` be added, and should it be on by default? Matters less than it did, because parts that weren't changed now keep their exact content. Suggested: decide after section 4, which changes the same code. The bug it exposed is in section 2 and doesn't need this decision.
- [ ] **Breaking schema changes.** Take [#1906] and [#1860] before 1.0.0, or not at all? Suggested: take both.
- [ ] **`Append(null)`.** [#2173] adds a public `Append(OpenXmlElement)`, which makes a literal `Append(null)` ambiguous, so it no longer compiles. Suggested: accept that.

## 2. Bug fixes

- [ ] **Attributes lost when processing markup compatibility ([#2181]).** Opening with `ProcessAllParts` for Office 2013 or later drops attributes from earlier versions, such as the value of `w14:ligatures`, and saving loses them.
  - `HasVersion` in `Framework/NamespaceExtensions.cs` compares with `==`. Change it to `version.AtLeast(resolver.GetVersion(ns))`.
  - `OpenXmlNamespaceTests.NamespacePrefixTest` and many error counts in `DocxTests01` expect the wrong behavior. Check each new count, because this fork's validation differs from upstream's.
- [ ] **Strict files corrupted after deleting a part ([#2156]).** After deleting a worksheet and saving, the file can't be reopened: `Part: /xl/worksheets/sheet1.xml doesn't exist in the package`. Opening and closing a strict file also leaves strict relationship types in `_rels/.rels`. In `Features/StrictNamespaceExtensions.cs`.
- [ ] **Comparing elements ([#2179]).** In `Equality/OpenXmlElementEqualityComparer.cs`. Keep the fix for comments and text nodes from `780e4400`.
  - A malformed attribute value throws a `FormatException`.
  - Unknown elements with different names or text are equal.
  - Identical list values, such as `sqref`, are never equal.
- [ ] **Percentages such as `"50%"` ([#2065]), together with [#2175].** `Int32Value.Value` throws and `HasValue` is false. In the theme of `Strict01.docx`, none of the 7 `a:tint` values can be read (only checked on net10.0).
  - `Int32Value.TryParse` from [#2175] has to accept `%` as well.
  - Use `int.TryParse` instead of the pull request's try/catch in `IsValidText`.
- [ ] **Macros kept by `ChangeDocumentType` ([#2039]).** Changing docm to docx keeps the `VbaProjectPart`. The pull request only fixes Word, but xlsm to xlsx and pptm to pptx have the same bug.
  - Use the recursive delete, because the glossary document can have these parts too.
  - Assert on `[Content_Types].xml` as well. See the investigation in section 5.
- [ ] **Missing `rels` content type ([#2090]).** `MainDocumentPart` is null and nothing is thrown. Throw an `OpenXmlPackageException` instead, as upstream's reviewers asked.
  - Look for the content type `application/vnd.openxmlformats-package.relationships+xml`, not for the extension `rels`, which can be different.
  - Don't port the pull request's code. It edits a copy in memory, so changes never reach the caller's stream, and it hides every exception.
- [ ] **A root element ignores its own prefix (part of [#2180]).** A worksheet that declares `xmlns:main` is written as `<x:worksheet>`, with children that use `main:`. `OpenXmlPartRootElement.WriteTo` calls `LookupNamespaceLocal(NamespaceUri)`, but needs `LookupPrefixLocal`.
- [ ] **Event tests that can't fail ([#2160]).** The insert and remove tests in `OpenXmlElementContextTests` pass `(element, element)`, so they wouldn't notice if the element and its parent were swapped. Pass `(element, parent)` and assert on both.

## 3. Schema fixes

`data/` has to stay the same as upstream's, so these can't be ported as edits to it.

- [ ] **Add `SchemaCorrections` to the generator models**, like `SchematronCorrections`.
  - Apply it as soon as a `SchemaNamespace` is deserialized, because `SchemaType.KnownChildren` is cached. The benchmarks in `GeneratorData.cs` need it too.
  - Each correction should fail the build when it no longer matches anything, so that it is noticed when upstream fixes the data.
- [ ] **Excel filters that mix values and dates ([#2146]).** A valid `x:filters` with both `filter` and `dateGroupItem` reports `Sch_UnexpectedElementContentExpectingComplex`. Make `CT_Filters` a sequence that starts with an optional choice of filters.
- [ ] **PowerPoint equations ([#1941]).** `a14:m` is generated without children. Cloning it drops the equation (only checked on net10.0), and validating reports `Sch_InvalidChildinLeafElement`.
  - The pull request only allows `m:oMath`, but the document in [the bug report](https://github.com/dotnet/Open-XML-SDK/issues/1033) has `m:oMathPara`. Allow both, once section 5 confirms it.
  - Changes the base class of `TextMath`, so it is breaking after 1.0.0.
- [ ] **Remove obsolete chart properties ([#1906]).** `pictureOptions` and `bubble3D` were removed from five chart series types in Office 2013. Also remove their entries from `DataModelWriterExtensions`. Breaking after 1.0.0.
- [ ] **IDs of PowerPoint table rows and columns ([#1860]).** `a16:rowId` and `a16:colId` load as `OpenXmlUnknownElement`. Lowest priority, because nothing is lost. It also changes `data/typed`, so that needs correcting too.

None of the test documents has `a14:m`, `a16:rowId`, `a16:colId` or mixed filters, so each needs a new one.

## 4. Performance

Do these in order.

- [ ] **Measure first.** The numbers in `docs/Differences.md` are from before the last three improvements. Run the `Scenarios` benchmarks again, and after each item below.
- [ ] **Look up child factories without allocating (part of [#2094]).** `ElementFactoryCollection` creates a temporary `ElementFactory` for each lookup. Only take that part, because [#2150] replaces the rest. It also makes [#1844] unnecessary.
- [ ] **Port the four stacked pull requests, one commit each:**
  1. [#2148]: elements keep less in memory. Claimed: 31% less for a large worksheet, together with [#2149].
  2. [#2149]: attribute values are created only when they are read.
  3. [#2150]: loading no longer gets slower with depth.
  4. [#2169]: `ChildElements[i]` uses a cached array. Claimed: 165 µs to 64 ns with 100,000 children.

  These parts of the fork are different and have to keep working:
  - Upstream's `ElementState` is `ElementMetadataState` here.
  - `ElementMetadataFactoryFeature` has a fix for validating on several threads.
  - Saving uses `IsAsLoaded` and `MarkChanged` to find changed parts. A value created late from its loaded text has to count as loaded, and `UnchangedPartTests` has to pass.
  - `HasAttributes` no longer creates state for elements without attributes. `AllocationTests` covers it.
  - The sizes in `ObjectSizeTests` change.
- [ ] **Write start tags without a list of attributes ([#2174]).** Should also remove the 4% extra memory of `OpenXmlWriter` that `docs/Differences.md` lists. After [#2149] it has to read `InnerText`, not `Value`, or it creates every value again. The async overload isn't covered by the pull request.
- [ ] **`Append(OpenXmlElement)` ([#2173]).** Avoids an array for each call. Depends on the decision in section 1.
- [ ] **Parse qualified names without an array ([#2042]).** Small gain.
- [ ] **Remember the last namespace ([#2167]).** Claimed: worksheets load 15% faster. It only remembers one namespace and allocates each time that changes, so also measure documents that switch often, such as Word documents with drawings.
- [ ] **Two ideas from the comments on [#2074].** Skip its pool of string builders.
  - `OpenXmlCompositeElement.InnerText`: return early for zero or one child. One child allocates 136 bytes now.
  - `AttributeMutualExclusive`: count the attributes first, and only build the text when there is an error.

## 5. Investigations

- [ ] **What `a14:m` can contain.** The definition of `CT_TextMath` wasn't found on the web pages of [MS-ODRAWXML](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/). Look in the PDF that they link to, and check a file saved by PowerPoint with an inline equation and one on its own line.
- [ ] **Other elements that are missing children.** Upstream [suspected](https://github.com/dotnet/Open-XML-SDK/issues/1033) that `a14:m` isn't the only one. Validate all the test documents, and list every element that reports `Sch_InvalidChildinLeafElement`.
- [ ] **Other values that can't be read.** Load all the test documents, and list every attribute that has text but where `HasValue` is false. So far only `%` was searched for. `Strict01.docx` is the only one that has it in DrawingML numbers, in 15 different attributes. Strict files can also have units, such as `1pt`.
- [ ] **Leftover `vbaProject` content type.** It stays in `[Content_Types].xml` even after the `VbaProjectPart` is deleted. Find out whether Office or virus scanners object to a docx that has it. If they do, find a way to remove it, because `System.IO.Packaging` has no API for that.
- [ ] **What else to delete with the macros.** Check whether `VbaDataPart`, `CustomizationPart`, the attached toolbars and Excel's macro sheets are allowed in documents without macros.
- [ ] **Child properties are still slow with many children.** They no longer allocate, but reading `ParagraphProperties` when there is none still took about 12 µs with 256 runs in a quick timing, the same as before. Each comparison gets the metadata of the child through `Features`. Measure again after [#2150], which gives elements their metadata when they are parsed.
- [ ] **Setting child properties.** [#2164] says that most of the remaining time goes to searching the list of allowed children for each existing child. [Issue 2163](https://github.com/dotnet/Open-XML-SDK/issues/2163) has two ideas: a dictionary in `CompiledParticle.Find`, and one pass over the children in `ParticleCollection.Set` where there are now two.
- [ ] **Escaping instead of removing.** Excel can store control characters in text as `_x0002_`. Check whether saving could do that where the schema allows it, so that nothing is lost. Relevant to [#2064].
- [ ] **An async reader ([#2075], [#1910]).** Neither can be ported. [#2075] still loads leaf elements synchronously, so it can block on a slow stream, and [#1910] is an unfinished draft. Needs its own design, if anyone needs it.

## 6. Dependencies

Dependabot is paused here, so these don't arrive on their own.

- [ ] Roslyn packages ([#2162]) and the 11.0.0 versions of the .NET libraries ([#2158]). Check that the generator still loads in the compilers it has to support.
- [ ] Svg 3.4.8 ([#2127]) and ObjectLayoutInspector 0.2.0 ([#2071]).
- [ ] Optional: run `ObjectSizeTests` on net472 as well ([#2151]).

## Reviewed, nothing to do

- Already here: [#2164], [#2168], [#2172], [#2176], [#2177], [#2178].
- [#2076] adds cancellation tokens that are only checked once, before opening.
- [#1959] is a prototype for a single element.
- Upstream's own build, CI and versions: [#2059], [#2105], [#2124], [#2135], [#2136], [#2137], [#2138], [#2161], [#2170].

[#1844]: https://github.com/dotnet/Open-XML-SDK/pull/1844
[#1860]: https://github.com/dotnet/Open-XML-SDK/pull/1860
[#1906]: https://github.com/dotnet/Open-XML-SDK/pull/1906
[#1910]: https://github.com/dotnet/Open-XML-SDK/pull/1910
[#1941]: https://github.com/dotnet/Open-XML-SDK/pull/1941
[#1959]: https://github.com/dotnet/Open-XML-SDK/pull/1959
[#2039]: https://github.com/dotnet/Open-XML-SDK/pull/2039
[#2042]: https://github.com/dotnet/Open-XML-SDK/pull/2042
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
