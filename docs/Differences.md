# Differences from Open-XML-SDK

How this fork differs from [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK).

Last compared on 2026-12-24, against upstream commit [`431ab05c`](https://github.com/dotnet/Open-XML-SDK/commit/431ab05cf160248cc3885a4a766026d4f8243792) (40 commits after v3.5.1).

**What ships is one package and assembly instead of four, with its own name, namespaces, version and supported frameworks, some bug fixes, less time and memory for most uses, and two new APIs from OpenXmlKit.** The rest of the changes are to code style, CI, tests, samples and build-time dependencies.

## Packages and assemblies

This fork will be published as one new package, `OfficeOpenXml`. It has one assembly, also named `OfficeOpenXml`, which contains everything from upstream's four:

- DocumentFormat.OpenXml
- DocumentFormat.OpenXml.Framework
- DocumentFormat.OpenXml.Features
- DocumentFormat.OpenXml.Linq

Both can be used in the same project, for example when a library depends on upstream's package. Their types aren't interchangeable: a `WordprocessingDocument` from one can't be passed to code that expects the other's.

A second package, `OfficeOpenXml.Html`, converts HTML to Word and Excel content. It is built on this library and has the same version. It was the OpenXmlHtml package, which uses upstream's package. See [Html.md](Html.md).

On .NET Framework, `OfficeOpenXml` depends on the `Microsoft.Bcl.HashCode` package. Upstream's packages have their own copy of that type instead.

The debugging symbols are inside the assembly. Upstream publishes them separately, as `.snupkg` packages.

## Bug fixes

These are all still in upstream:

- Validating on several threads could report errors that aren't there, such as a duplicate attribute value (`Sem_UniqueAttributeValue`). It happened when two threads were the first to use an element type at the same moment. The fix is in `ElementMetadataFactoryFeature`. Commit: [`480981a2`](https://github.com/Papyrine/OfficeOpenXml/commit/480981a22c386baebc69de2b675e752c2f3c68b0).
- Validating a document that refers to a header, footer, image or other part with a relationship ID that doesn't exist threw a `NullReferenceException`. It now reports `Sem_InvalidRelationshipId`. The fix is in `RelationshipTypeConstraint`. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- `DeletePartsRecursivelyOfType` crashed the process with a stack overflow when parts refer to each other, as slide masters and slide layouts do. The fix is in `OpenXmlPartContainer`. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- Reloading a package failed on .NET Framework after parts had been removed from it, because a dictionary was changed while it was being read. The fix is in `PackageFeatureBase`. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- `Sem_AttributeMutualExclusive` errors contained the name of an internal class where the attribute names should be. The fix is in `AttributeMutualExclusive`. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- `HexBinaryValue.TryGetBytes` and `TryWriteBytes` accepted text with a space in it, which isn't valid hexadecimal. They now return false. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- `HexBinaryValue.Create` crashed the process with a stack overflow on .NET when it was given an array that needs more than the stack, which is about 260 KB for the usual 1 MB. Commit: [`bbbcf72e`](https://github.com/Papyrine/OfficeOpenXml/commit/bbbcf72e4e990d5e97c9e624ac4782e87f12d2a1).
- Text next to child elements was written without escaping it, so `&` and `<` gave invalid XML. In elements the library doesn't know, CDATA text was read with its `<![CDATA[` and `]]>`. The fixes are in `OpenXmlMiscNode` and `OpenXmlUnknownElement`. Commit: [`a94c23c1`](https://github.com/Papyrine/OfficeOpenXml/commit/a94c23c12f5481a46d31cd3f0b42ae187c460502).
- Reading the attributes of an XML comment, a processing instruction or text next to child elements erased it. So did comparing two elements that contain the same ones, or getting their hash code. With `RequireParsed`, elements also counted as equal when only these were different. The fixes are in `OpenXmlMiscNode` and `OpenXmlElementEqualityComparer`. Commit: [`780e4400`](https://github.com/Papyrine/OfficeOpenXml/commit/780e440081922abcdfcbec509af5c8219e736a5a).
- References by index, such as the `BorderId` of a cell format, were compared with the number of all elements in the part, so many that were out of range weren't reported. They now report `Sem_MissingIndexedElement`. The fix is in `IndexReferenceConstraint`. Commit: [`a94c23c1`](https://github.com/Papyrine/OfficeOpenXml/commit/a94c23c12f5481a46d31cd3f0b42ae187c460502).
- Four of those rules, for the value metadata of cells and for cells in the revision log, counted the wrong elements. They are corrected in the generator, in `SchematronCorrections`. Commit: [`a94c23c1`](https://github.com/Papyrine/OfficeOpenXml/commit/a94c23c12f5481a46d31cd3f0b42ae187c460502).
- Range checks and comparisons of attributes ignored numbers with a minus sign or an exponent, so a chart margin of -1 wasn't reported. The fix is in `SemanticConstraint`. Commit: [`a94c23c1`](https://github.com/Papyrine/OfficeOpenXml/commit/a94c23c12f5481a46d31cd3f0b42ae187c460502).
- Two errors about the length of a value didn't say which attribute or element they were about. The fix is in `StringValidator`. Commit: [`a94c23c1`](https://github.com/Papyrine/OfficeOpenXml/commit/a94c23c12f5481a46d31cd3f0b42ae187c460502).
- Markup compatibility processing for Office 2013 or later removed the ignorable attributes and elements of Office 2010, such as `w14:ligatures`, as if those versions didn't understand them. It also took the `mc:Fallback` where an `mc:Choice` requires an Office 2010 namespace. Validating for those versions read the fallback too, so it reported errors in content that Office doesn't use. A version now understands the namespaces of every version before it. The fix is in `NamespaceExtensions`. Commit: [`6d449600`](https://github.com/Papyrine/OfficeOpenXml/commit/6d449600f154ff34dd3bce47d709e01a140e33a5).
- Saving a strict document brought back the relationships that were removed after opening it, for example by `DeletePart`. The file then referred to parts that it doesn't have, and reading them after opening it again threw an `InvalidOperationException`. A strict document that was saved without reading its parts also kept the strict relationship types in `_rels/.rels`. The fix is in `StrictNamespaceExtensions`. Commit: [`bd7e5190`](https://github.com/Papyrine/OfficeOpenXml/commit/bd7e5190621276a93a355a6c8e295498a0491b5d).
- Comparing elements with `OpenXmlElementComparers` threw a `FormatException` when an attribute had a value that its type can't read, such as `w:pos="bad"`. Elements the library doesn't know counted as equal when their names or text were different. Elements with a list attribute, such as `sqref`, were never equal to another element, so a `HashSet` didn't find them. The fix is in `OpenXmlElementEqualityComparer`. Commit: [`eb7e5061`](https://github.com/Papyrine/OfficeOpenXml/commit/eb7e506134de6eaccaa02a76cde10cc4f6a483d2).
- Numbers that are written as a percentage, as strict documents do in `<a:tint val="50%"/>`, couldn't be read: `Value` threw a `FormatException` and `HasValue` was false. `Int32Value` now reads them as 1000ths of a percent, which is what the other documents have, so `50%` is 50000. Validation still reports them, because the type of these attributes is `xsd:int`. The fix is in `Int32Value`. Commit: [`49bbc292`](https://github.com/Papyrine/OfficeOpenXml/commit/49bbc2926c05e4ffe32b704e0f619ded6a8f9b97).
- `ChangeDocumentType` kept the macros when a document was changed to a type that can't have them, for example from docm to docx, from xlsm to xlsx or from pptm to pptx. It now deletes the `VbaProjectPart`, in Word also the one of the glossary document. `[Content_Types].xml` still names the content type of the macros, because `System.IO.Packaging` can't remove it. The fix is in `TypedPackageFeatureCollection`. Commit: [`9f61b8a4`](https://github.com/Papyrine/OfficeOpenXml/commit/9f61b8a4e76f5d4c605171ff5a1445a14f427d04).
- A package whose `[Content_Types].xml` gives its relationships no content type opened without an error, but its parts weren't found, so `MainDocumentPart` was null. Opening it from a file, or from a stream that can seek, now throws an `OpenXmlPackageException`. The fix is in `StreamPackageFeature`. Commit: [`dc237f06`](https://github.com/Papyrine/OfficeOpenXml/commit/dc237f0635ad5e68cd37d0d6fb66c5d39dd5a449).
- The root element of a part ignored the prefix that it declares for its own namespace. `<main:worksheet xmlns:main="...">` was saved as `<x:worksheet>` with both prefixes declared, and with children that still used `main`. It is now written with its own prefix. The fix is in `OpenXmlPartRootElement`. Commit: [`dc3d2bf0`](https://github.com/Papyrine/OfficeOpenXml/commit/dc3d2bf0ce117cc0a2c3346a1c188a5ed5cb5b46).
- Changing an item of a list value, such as one range of `sqref`, could be lost. After `HasValue`, validation or reading `InnerText`, the list kept the text it had, and that was saved. Reading the items had the opposite problem: it counted as a change, so the part was written again. A list now compares its items with its text once it has handed them out, so a changed item is saved and reading isn't a change. The fix is in `ListValue`. Commit: [`9861f6f4`](https://github.com/Papyrine/OfficeOpenXml/commit/9861f6f43f9847624110a37157bb951be6763886).
- The filter of an Excel column, `x:filters`, couldn't have values and dates at once: a `filter` followed by a `dateGroupItem` was reported as `Sch_UnexpectedElementContentExpectingComplex`. The schema files have a choice of the two, where the standard has a sequence. Excel 16.0 opens and saves such a list, and refuses to open one with a date before a value, which is still reported. Microsoft's notes on Office 2007 say that it wanted one or the other. That wasn't tried, and validating for Office 2007 now accepts both as well. The type is corrected in the generator, in `SchemaCorrections`. Commit: [`87b0b3bb`](https://github.com/Papyrine/OfficeOpenXml/commit/87b0b3bb57233a00d60e78de2c6df723ba72e1c3).
- Opening a file for reading could change it. When a relationship has a target that .NET can't read as a URI, such as the link `mailto:one@`, the library replaces the target with an address of its own while the document is open. `Open(path, false)` did that in the file itself, which it opened a second time for writing, and never put the target back, so it was lost. It threw an `ObjectDisposedException` when the file was read-only, and an `IOException` when something else had the file open. The target is now only replaced in the temporary copy that is made of such a file. Streams weren't affected. The fix is in `FilePackageFeature`. Commit: [`e683b983`](https://github.com/Papyrine/OfficeOpenXml/commit/e683b98397ecc12df82d1718322c08769ee70353).
- On .NET, the `Uri` of such a relationship showed the address that the library made up when it was put into text with `$"{uri}"`, `string.Format` or `StringBuilder.Append`, for example `rewritten://c78be797-ad57-4e85-90ea-ff7c456bbe16/`. `ToString` had the target, and the others now have it too. `OriginalString`, `AbsoluteUri` and the other properties of the `Uri` still have the made-up address. The fix is in `PackageUriHandlingExtensions`. Commit: [`ef82deab`](https://github.com/Papyrine/OfficeOpenXml/commit/ef82deab60961eebb2a09a9fc41a1f874a7797a0).
- The target of such a relationship was lost when the document was written in any way but closing it unchanged, and the made-up address stayed in its place. That happened in a clone made with `Clone(stream)` or `Clone(path)`, in a document that was closed after a relationship of the same part was added or removed, such as a second link or a part of the sheet, and in another document that the `Uri` of the link was given to. `Save` wrote the made-up address too, and only closing the document put the target back. The target is now put back before everything that writes the relationships, and it is only replaced again when the package next has to read them. A clone that is opened for reading reads a temporary copy of what was written. A clone that is made with `CompatibilityLevel.Version_2_20` still gets the made-up address, because that level doesn't handle such targets. The fix is in `PackageUriHandlingExtensions`. Commit: [`d5ca3f2c`](https://github.com/Papyrine/OfficeOpenXml/commit/d5ca3f2c615b78a81f24bcd3812b15b22b04f3a3).
- Copying a null `Base64BinaryValue` with `new Base64BinaryValue(source)` gave an empty value. It now throws, as the other simple types do. Commit: [`8b7ece05`](https://github.com/Papyrine/OfficeOpenXml/commit/8b7ece053c2077d6dca5dc7518836261474db2e0).
- Using anything in `Linq.P188`, the names of the elements of modern PowerPoint comments, threw a `TypeInitializationException`. Its obsolete field `ext` was made from another field that wasn't set yet. Commit: [`7ab0979c`](https://github.com/Papyrine/OfficeOpenXml/commit/7ab0979c91c7ec906aa7db8287e1409256a81703).
- ISO Strict has other names and values for some attributes, which are translated when they are read. In text, as in `new Indentation(xml)`, `OuterXml` and `InnerXml`, and with `OpenXmlReader`, attributes were translated even if they weren't strict. So `<w:ind w:left="10"/>` set `Start` and not `Left`, and was written as `w:start="10"`. A `w:jc` with the value `start` became `left`. They are now only translated when their namespace is a strict one. An attribute without a namespace can't tell, so it is still translated. The fix is in `XmlConvertingReader`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- A part that was added with a relationship ID that was already in use was lost without an error. A link, an external relationship or media can have the ID as well as a part. `AddNewPart` only looked at other parts, and `AddImagePart`, `AddPart`, `CreateRelationshipToPart` and `AddExtendedPart` at nothing. The part was there until the document was closed, and was gone when it was opened again. When another part had the ID, that one couldn't be found by it until then. Changing the ID of a part with `ChangeIdOfPart` to that of a link lost the part too. All of them now throw an `ArgumentException`, and add nothing to the document. The fix is in `OpenXmlPartContainer`. Commit: [`4a5351ce`](https://github.com/Papyrine/OfficeOpenXml/commit/4a5351ce9563faa6f92f6c86d78bc34823cb3e44).

Because of these, a document can get validation errors here that upstream doesn't report, and the other way around.

## Performance

These are changed in the API that both have:

- **Saving only writes the parts that were changed.** Upstream writes every part whose root element was loaded, even if it was only read. Parts that weren't changed now also keep their exact content. These are still always written: parts with an `IPartRootEventsFeature`, documents opened with markup compatibility processing, and strict documents. Calling `Save` on a root element always writes it too. Commit: [`6132276a`](https://github.com/Papyrine/OfficeOpenXml/commit/6132276a96ca7e5e17f1428cd358ed6d6dfd0281).
- **Properties that get or set a child element**, such as `RunProperties.Bold` and `Cell.CellValue`, no longer allocate memory for each comparison with the children that the element can have. The fix is in `OpenXmlSchemaType`. Commit: [`d9b2f3e2`](https://github.com/Papyrine/OfficeOpenXml/commit/d9b2f3e2ced986e00df25b7d9da9017f3c7efc4e).
- **Elements without attributes** no longer allocate memory for them when they are written, or when `HasAttributes` or `GetAttributes` is called. The fix is in `OpenXmlElement`. Commit: [`d9b2f3e2`](https://github.com/Papyrine/OfficeOpenXml/commit/d9b2f3e2ced986e00df25b7d9da9017f3c7efc4e).
- **Reading elements** no longer allocates an object for each one, to find its class from its name. Reading the 37,523 cells of a worksheet allocated 24.0 MB, where it was 29.0 MB before and 33.8 MB with upstream's package. Reading them with `OpenXmlReader` took 46.0 ms, where it was 49.9 ms before and 48.1 ms with upstream's package. The fix is in `ElementFactoryCollection`. Commit: [`ba7e99af`](https://github.com/Papyrine/OfficeOpenXml/commit/ba7e99af4305293d559daf422c540ca66ffce6b5).
- **Elements take less memory.** What few elements have is now in one object that an element only gets when it needs it: its feature collection, XML that isn't parsed yet, attributes that aren't in its schema, namespace declarations and markup compatibility attributes. An element that is read no longer gets a feature collection, and no room for attribute values until it has one. Each element is 24 bytes smaller. A worksheet of 50,000 rows of 10 cells keeps 182 MB once it is loaded, where it was 227 MB before and 223 MB with upstream's package. Reading the cells of a smaller worksheet took 54.8 ms and allocated 18.5 MB, where it was 74.7 ms and 24.0 MB before, and 95.7 ms and 33.8 MB with upstream's package. This is upstream's pull request [#2148](https://github.com/dotnet/Open-XML-SDK/pull/2148), which isn't merged there. Commit: [`cade2837`](https://github.com/Papyrine/OfficeOpenXml/commit/cade28371da15314dc93a3000e1d5b70056a2cee).
- **Attribute values are created when they are read.** An attribute that is loaded keeps its text, and its `StringValue`, `EnumValue` or other value is created the first time that it is asked for. Writing, cloning, `GetAttributes` and `HasAttributes` use the text. A worksheet of 50,000 rows of 10 cells keeps 156 MB once it is loaded, where it was 182 MB before and 223 MB with upstream's package. After reading the index of every row and the reference and type of every cell, it keeps 182 MB. Reading the cells of a smaller worksheet with `OpenXmlReader` took 41.3 ms and allocated 15.7 MB, where it was 45.2 ms and 18.0 MB before, and 48.6 ms and 33.3 MB with upstream's package. Reading the text of a Word document took 6.9 ms and allocated 2.5 MB, where it was 7.7 ms and 2.9 MB before, and 8.6 ms and 3.9 MB with upstream's package. This is upstream's pull request [#2149](https://github.com/dotnet/Open-XML-SDK/pull/2149), which isn't merged there. Commit: [`f9d125e4`](https://github.com/Papyrine/OfficeOpenXml/commit/f9d125e4ae23e90a9f25e6d27950eefa707faddb).
- **Reading doesn't get slower with depth.** Each element that was read looked for three things by walking up to the root of its part: the settings for loading, the known namespaces and what creates its metadata. So an element took longer to read the deeper it was. They are now found once for the part and passed down. Reading 5,000 paragraphs inside ten nested tables took 4.1 ms, where it was 8.2 ms before and 8.6 ms with upstream's package. Reading the 37,523 cells of a worksheet took 41.7 ms, where it was 53.2 ms before and 96.2 ms with upstream's package. Reading the text of a Word document took 5.5 ms, where it was 6.9 ms before and 8.6 ms with upstream's package. The memory allocated didn't change. This is upstream's pull request [#2150](https://github.com/dotnet/Open-XML-SDK/pull/2150), which isn't merged there. Commit: [`1360cacd`](https://github.com/Papyrine/OfficeOpenXml/commit/1360cacd19022c494fa4dbab39d8d78448e8df4d).
- **`ChildElements[i]`** reads from an array of the children. Each read used to walk the list of children from the start, so a loop over all of them by index took four times as long for twice as many. The array is created by the first read and discarded when the children change. It takes 8 bytes for each child. Reading each of 1,000 children by index took 6 µs and allocated the 8 KB of the array, where it took 730 µs and allocated nothing with upstream's package. `Count` uses the array too once it is there, and `InsertAt` no longer counts the children first. This is upstream's pull request [#2169](https://github.com/dotnet/Open-XML-SDK/pull/2169), which isn't merged there. Commit: [`d20c1f4e`](https://github.com/Papyrine/OfficeOpenXml/commit/d20c1f4e02266f988e78fac4c23ef98f3c8fd6f9).
- **`OpenXmlWriter.WriteStartElement`** writes the attributes of the element without making a list of them first. Writing the start tag of a row or a cell allocates nothing now. Creating a worksheet of 100,000 cells with `OpenXmlWriter` took 85.3 ms and allocated 48.7 MB, where it takes 105.6 ms and 83.9 MB with upstream's package. `WriteStartElementAsync` still makes the list. This is upstream's pull request [#2174](https://github.com/dotnet/Open-XML-SDK/pull/2174), which isn't merged there. Commit: [`75cc52b8`](https://github.com/Papyrine/OfficeOpenXml/commit/75cc52b8261b9ea939cdb52a8bbd6e283c43a0b3).
- **`GetAttributes`** returns a list with room for the attributes that the element has, and no more. For a row with one attribute it allocates 88 bytes, where it was 472 before and 184 with upstream's package. Upstream's list now has room for every attribute that the element can have, which is 13 for a row. That change isn't in a package yet. Commit: [`0227604a`](https://github.com/Papyrine/OfficeOpenXml/commit/0227604ac2fb2fb4d24567b6bf30470d8f6ae934).
- **`Append` with one element** no longer creates an array for it, which was 32 bytes for each call. Building 100 paragraphs by appending one element at a time took 2.4 µs and allocated 19.6 KB, where it takes 2.9 µs and 36.0 KB with upstream's package. The smaller elements are part of that difference. This is upstream's pull request [#2173](https://github.com/dotnet/Open-XML-SDK/pull/2173), which isn't merged there. Commit: [`19807bc7`](https://github.com/Papyrine/OfficeOpenXml/commit/19807bc71370e18636df4dde5516646d14425b20).
- **Names in markup compatibility attributes** are parsed without an array for each one, which was 40 bytes. These are the names in `mc:ProcessContent`, `mc:PreserveElements` and `mc:PreserveAttributes`, when a document is opened with markup compatibility processing or validated. Upstream's package creates the array. This is upstream's pull request [#2042](https://github.com/dotnet/Open-XML-SDK/pull/2042), which isn't merged there. Commit: [`a1bcb66d`](https://github.com/Papyrine/OfficeOpenXml/commit/a1bcb66dfea8368529ecbe97c2a3211715b90006).
- **The namespace of an element** is looked up in one dictionary, and not at all when it is the same as for the element before. Reading looked it up in three dictionaries for every element, and in one more each time it asked the reader for a namespace. Reading the 37,523 cells of a worksheet took 32.3 ms, where it was 41.7 ms before and 96.5 ms with upstream's package. Reading the text of a Word document took 4.2 ms, where it was 5.5 ms before and 8.5 ms with upstream's package. Reading the text of a presentation, where the namespace changes often, took 3.0 ms, as before, and 3.4 ms with upstream's package. Nothing is allocated for it. Upstream's pull request [#2167](https://github.com/dotnet/Open-XML-SDK/pull/2167), which isn't merged there, has the same idea, but allocates an object each time the namespace changes. Commit: [`de7db857`](https://github.com/Papyrine/OfficeOpenXml/commit/de7db85733ff432db123ee761d2113a0720567c3).
- **`InnerText`** of an element with one child returns the text of that child, where it used to copy it through a `StringBuilder`. For a run with one text it allocates nothing, where it was 144 bytes before and is with upstream's package. For a paragraph with one run it was 288 bytes. Reading the 37,523 cells of a worksheet, which gets the shared strings this way, allocated 15.3 MB, where it was 16.0 MB before and 33.8 MB with upstream's package. Reading the text of a Word document allocated 2.3 MB, where it was 2.5 MB before and 3.9 MB with upstream's package. The idea is from the comments on upstream's pull request [#2074](https://github.com/dotnet/Open-XML-SDK/pull/2074). Commit: [`79cc5a2b`](https://github.com/Papyrine/OfficeOpenXml/commit/79cc5a2b5ebd66d60ae513acb6ebb1027cb464f6).
- **Attributes that exclude each other** are counted before their names are put into text, which only an error needs. Validating the tab colour of a worksheet allocated 1,648 bytes, where it was 3,840 before and 3,664 with upstream's package. An attribute that was loaded is counted without creating its value. This is from the same comments. Commit: [`79cc5a2b`](https://github.com/Papyrine/OfficeOpenXml/commit/79cc5a2b5ebd66d60ae513acb6ebb1027cb464f6).
- **A document that is opened for reading is no longer copied first.** Every such document was copied to a temporary file when it was opened, because a relationship can have a target that .NET can't read as a URI, and replacing that target needs something that can be written to. The copy is now made when a part with such a target is found, which few documents have. Opening a workbook of 40 MB for reading and closing it took 0.25 ms from a file and 0.14 ms from a stream, where it was 17.1 ms and 18.4 ms before, and 16.7 ms and 17.6 ms with upstream's package. For a presentation of 1.4 MB it took 0.8 ms and 0.7 ms, where it was 2.6 ms and 2.4 ms before, and 2.6 ms and 2.3 ms with upstream's package. Those times are from a stopwatch, the best of seven rounds of 20. In the benchmarks, reading the text of a presentation took 1.5 ms, where it was 3.0 ms before and 3.6 ms with upstream's package, and reading the text of a Word document took 3.6 ms, where it was 4.2 ms before and 9.1 ms with upstream's package. Two things are different while a document is open for reading. Its file stays open, so Windows doesn't let anything else write to the file, move it or delete it, though it can still be read. And a stream that the document was opened on has to stay open and unchanged. With upstream's package the file can be deleted and the stream closed once the document is open, because the document only reads its copy. `CreateFromTemplate` now closes the template once it is copied, which it never did. Commit: [`f41656b4`](https://github.com/Papyrine/OfficeOpenXml/commit/f41656b483c9e9048f518609d5efeb645e507217).
- **`RemoveAllChildren<T>` and `PreviousSibling<T>`** go through the children once or twice. An element only knows the one after it, so both used to start again from the first child for each step back, and took four times as long for twice as many children. Removing 4,000 runs from a paragraph with 8,000 children took 0.04 ms, where it was 14.4 ms before and 19.0 ms with upstream's package. Finding that none of the 999 children before one has the type took 4.2 µs, where it was 564 µs before and 704 µs with upstream's package. When the child just before it has the type, it takes as long as before. None of these allocate anything. `RemoveAllChildren<T>` no longer calls `RemoveChild` for each child, which only matters to a class that overrides it. Commit: [`3931ee4b`](https://github.com/Papyrine/OfficeOpenXml/commit/3931ee4ba83b28b90576eb4f2c35fedf018a6aba).
- **`Descendants` and `Descendants<T>`** share one iterator, which checks the type itself. `Descendants<T>` used to go through the iterator of `Descendants`. Finding the texts among 100,000 elements took 1.4 ms, where it was 2.2 ms before and 2.1 ms with upstream's package. For a paragraph with one run and its text it took 47 ns and allocated 144 bytes, where it was 76 ns and 192 bytes before, and 70 ns and 192 bytes with upstream's package. Commit: [`3931ee4b`](https://github.com/Papyrine/OfficeOpenXml/commit/3931ee4ba83b28b90576eb4f2c35fedf018a6aba).
- **Validating references to another part**, such as from the style of a cell to the formats in the styles part, looks for that part once. It used to split the path to the part and go through the parts of the workbook again for every styled cell. Validating 20,000 styled cells in 50 sheets took 81 ms and allocated 35 MB, where it was 110 ms and 53 MB before, and 135 ms and 80 MB with upstream's package. In one sheet they took 100 ms and 34 MB, where it was 107 ms and 52 MB before, and 138 ms and 78 MB with upstream's package. The times in this entry and the two above it are from a stopwatch, the averages over three processes. Commit: [`3931ee4b`](https://github.com/Papyrine/OfficeOpenXml/commit/3931ee4ba83b28b90576eb4f2c35fedf018a6aba).
- **The patterns that text has to match**, such as that of a GUID, are checked by code instead of regular expressions. There are 26 of them. Only validation uses them, but reading a document created some of them too. For the first document in a process, a Word document, they took 4.3 ms when it was only read, and 15.1 ms when it was read and validated. Now they take nothing and 1.3 ms. For a workbook it was 3.2 ms and 13.2 ms, and is nothing and 1.0 ms. Upstream has the same regular expressions and creates them at the same time. The times are from a stopwatch around the patterns, the medians of seven processes. Every pattern accepts what it did before. The code is in `SchemaPattern`. Commit: [`259e01db`](https://github.com/Papyrine/OfficeOpenXml/commit/259e01db2f240da023abc945ad259c34d8c8f032).
- **Numbers with limits**, such as the style of a cell, are compared with the limits before those are put into text, which only an error needs. Validating 20,000 styled cells in one sheet allocated 20.4 MB, where it was 21.7 MB before and 63.0 MB with upstream's package. The fix is in `AttributeValueRangeConstraint`. Commit: [`259e01db`](https://github.com/Papyrine/OfficeOpenXml/commit/259e01db2f240da023abc945ad259c34d8c8f032).
- **`InnerText` of an element with several levels below it** puts the text together once. Each level used to copy the text of the levels below it, and to create a `StringBuilder` even if only one of its children had text, or none. For the body of a Word document with 10,953 characters it took 90 µs and allocated 54 KB, where it was 129 µs and 499 KB before, and 137 µs and 662 KB with upstream's package. For a run with properties and one text it allocates nothing. `InnerText` no longer calls the `InnerText` of descendants that have children, which only matters to a class that derives from `OpenXmlCompositeElement` and overrides it. Commit: [`259e01db`](https://github.com/Papyrine/OfficeOpenXml/commit/259e01db2f240da023abc945ad259c34d8c8f032).
- **Saving writes each part once.** After `Save`, closing the document used to write every part that was created or changed a second time. A part that was saved now counts as unchanged until something in it changes. Creating a Word document of 1,000 paragraphs, saving and closing it took 1.97 ms and allocated 1.3 MB, where it was 3.38 ms and 1.7 MB before, and 4.41 ms and 2.4 MB with upstream's package. Changing every text of the Word documents, saving and closing them took 171 ms and allocated 91 MB, where it was 289 ms and 113 MB before, and 318 ms and 120 MB with upstream's package. The fix is in `OpenXmlPartRootElement` and `SaveNumber`. The times in this entry and the six below it are from a stopwatch, the averages of two processes. "The documents" are a sixth of the Word documents, and a fifth of the workbooks and presentations, that [Morph](https://github.com/Papyrine/Morph) uses in its tests. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **Finding the child before another** no longer starts from the first child each time. `PreviousSibling`, `InsertBefore`, `InsertBeforeSelf`, `Remove`, `RemoveChild` and `ReplaceChild` need it, and an element only knows the child after it. So doing one of them for each child took four times as long for twice as many children. Now a search continues where the last one ended. After two long searches without a change in between, it uses the array that `ChildElements[i]` reads from. Going backwards through 2,000 children took 0.06 ms, where it was 8.5 ms before and 4.5 ms with upstream's package. Inserting 2,000 paragraphs before the section properties of a body took 0.04 ms, where it was 8.5 ms before and 4.7 ms with upstream's package. Removing every third of 2,000 took 0.08 ms, where it was 1.9 ms before and 1.2 ms with upstream's package. Changing children in no particular order still takes a walk for each. The code is in `OpenXmlCompositeElement` and `ChildLookup`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **Loading elements** does less for each attribute and name. The text of an attribute goes straight into the array of its element, and is only looked up as a namespace of a strict document when it starts like one. The class of an element is first looked for by the name without the namespace, and the last two namespaces are remembered, not one. Opening the documents and going through all of their elements took 100 ms for Word, 11.6 ms for Excel and 57.5 ms for PowerPoint, where it was 112 ms, 12.5 ms and 60.9 ms before, and 264 ms, 32.3 ms and 151 ms with upstream's package. It allocates as much as before. The changes are in `OpenXmlElement`, `ElementFactoryCollection` and `XmlConvertingReader`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **`CloneNode`** copies the attributes and the metadata of each element directly. Opening the Word documents and cloning each body five times took 62 ms, where it was 75 ms before and 163 ms with upstream's package. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **`OpenXmlReader`** only reads the attributes of an element, and the content of one that can't have children, when something asks for them. `LoadCurrentElement` returns such an element itself, where it used to return a copy. Going through a worksheet of 50,000 cells took 19.8 ms and allocated 6.9 MB, where it was 27.6 ms and 11.2 MB before, and 44.8 ms and 21.4 MB with upstream's package. Loading each row of it took 26.2 ms, where it was 31.1 ms before and 55.5 ms with upstream's package. The reader also opens its part only for reading. The changes are in `OpenXmlPartReader`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **Validating attributes and children** does less when there is nothing to report. Attributes that aren't set are skipped, the description of a type is only looked up for an error, and an element without markup compatibility attributes needs no delegate and no stack. Validating the documents took 249 ms for Word, 150 ms for PowerPoint and 45.6 ms for Excel, where it was 297 ms, 182 ms and 53.4 ms before, and 477 ms, 318 ms and 89.5 ms with upstream's package. For Word it allocated 128 MB, where it was 172 MB before and at least 220 MB with upstream's package. The changes are in `SchemaTypeValidator`, `NumberValidator`, `StringValidator`, `ElementParticle`, `ValidationTraverser` and `MCContext`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **Properties that get or set a child** take less time when there are many children. Children of the same type that follow each other are compared once. For a paragraph with 256 runs, reading `ParagraphProperties` when there is none took 0.26 µs, where it was 0.40 µs before and 5.9 µs with upstream's package. Setting it took 9.5 µs, where it was 88 µs before and 745 µs with upstream's package. The changes are in `ParticleCollection`, `ParticleExtensions` and `CompiledParticle`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **Opening and closing a document with many parts** copies less. The relationships of each part are only read into an `XDocument` when one of them has a target that .NET can't read as a URI, and what to call when the document is closed is in a list, where adding to it used to copy all that was there. The documents have too few parts for a difference that can be measured. The changes are in `PackageUriHandlingExtensions` and `PackageFeatureCollection`. Commit: [`9a8ae06b`](https://github.com/Papyrine/OfficeOpenXml/commit/9a8ae06b77244f13928d387c8fea1059ae3479dc).
- **The source generator** reads its data files with less copying, and looks up and parses each validation rule once. This only makes building this repository faster, not apps that use the package. Commit: [`302ae0aa`](https://github.com/Papyrine/OfficeOpenXml/commit/302ae0aa0be369c852425c5cfa88b7adcc4164f3).

To notice changes, string and list attribute values are 8 bytes larger in memory. The other values are the same size.

No other difference is expected, and [the measurements](#measurements) show no use that is slower. Dropping frameworks only removed code that net10.0 and .NET Framework 4.7.2 apps never ran, combining the assemblies only moved code, and the code style changes don't change what the code does. Two things make the compiled net472 code slightly different:

- Upstream compiles .NET Framework with `peverify-compat`, which makes the compiler copy some structs held in read-only fields before using them. This fork doesn't.
- Upstream has its own versions of newer .NET APIs for .NET Framework. This fork uses the ones from [Polyfill](https://github.com/SimonCropp/Polyfill).

### Measurements

**Reading a document took 58% to 80% less time than with upstream's package, and 18% to 62% less memory. Creating one took 16% to 26% less time and 35% to 42% less memory, and 51% less time when `Save` is called before it is closed. Validating one took 48% less time and 61% less memory. Changing a document and saving it took 46% less time for Word, 60% for Excel and 9% to 13% for PowerPoint, which is the only one that allocated more, by 1% to 5%.**

| | Upstream | This fork | Time ratio | Upstream allocated | This fork allocated |
|---|--:|--:|--:|--:|--:|
| **Word** | | | | | |
| Create a document | 0.54 ms | 0.40 ms | **0.74** | 0.49 MB | **0.32 MB** |
| Create a document, call `Save` and close it | 0.90 ms | 0.44 ms | **0.49** | 0.55 MB | **0.34 MB** |
| Read the text | 8.91 ms | 2.97 ms | **0.33** | 3.93 MB | **1.99 MB** |
| Read the text of 5,000 paragraphs in ten nested tables | 9.09 ms | 1.84 ms | **0.20** | 2.83 MB | **1.28 MB** |
| Replace text and save | 10.89 ms | 5.87 ms | **0.54** | 5.25 MB | **3.54 MB** |
| Validate | 29.45 ms | 15.38 ms | **0.52** | 18.03 MB | **6.96 MB** |
| **Excel** | | | | | |
| Create, 10,000 cells | 13.16 ms | 9.72 ms | **0.74** | 8.59 MB | **5.25 MB** |
| Create with `OpenXmlWriter`, 100,000 cells | 107.26 ms | 90.53 ms | **0.84** | 83.90 MB | **48.72 MB** |
| Read the cells | 105.83 ms | 24.00 ms | **0.23** | 33.78 MB | **15.20 MB** |
| Read the cells with `OpenXmlReader` | 50.68 ms | 21.35 ms | **0.42** | 33.31 MB | **14.74 MB** |
| Read the cells of a workbook that is open for editing | 120.20 ms | 24.14 ms | **0.20** | 40.89 MB | **15.50 MB** |
| Update a cell and save | 92.52 ms | 36.95 ms | **0.40** | 32.78 MB | **20.47 MB** |
| **PowerPoint** | | | | | |
| Read the text | 3.44 ms | 1.41 ms | **0.41** | 2.81 MB | **2.32 MB** |
| Replace text and save | 3.86 ms | 3.50 ms | **0.91** | 6.02 MB | 6.10 MB |
| Add a slide and save | 2.48 ms | 2.17 ms | **0.87** | 5.35 MB | 5.60 MB |
| **First use in a new process** | | | | | |
| Create a Word document | 23.38 ms | 21.17 ms | **0.91** | 0.49 MB | **0.32 MB** |
| Read the text of a Word document | 187.56 ms | 148.13 ms | **0.79** | 3.96 MB | **2.01 MB** |

- A time ratio is in bold when each process of this fork took less time than every process of upstream's package. For first use, it is when all 20 took less than the median of upstream's package. Memory in bold differs by more than 10%.
- **Changing and saving** allocates more with System.IO.Packaging 11 than with version 10. This fork ran with 11.0.1, which its package depends on, and upstream's package with 10.0.2, which that one depends on. On .NET 11, version 11 writes a changed part to a new buffer that starts empty and has to grow, where version 10 used the one that the part was read into. With 10.0.2, an earlier version of this fork allocated 5.80 MB for replacing text in a presentation and 18.85 MB for updating a cell. With 11.0.1, the same version allocated 6.13 MB and 20.41 MB.

What is done for nearly every element, so that small costs add up:

| | Upstream | This fork | Time ratio | Upstream allocated | This fork allocated |
|---|--:|--:|--:|--:|--:|
| Set five child properties of `RunProperties` | 4,985 ns | 857 ns | 0.17 | 13,176 B | 728 B |
| Create a `Cell` with a `CellValue` | 121 ns | 63 ns | 0.52 | 416 B | 136 B |
| Get a child property that is set | 93 ns | 10 ns | 0.11 | 384 B | 0 B |
| Get a child property that isn't set | 88 ns | 11 ns | 0.13 | 320 B | 0 B |
| `HasAttributes` of a new `Paragraph` | 50 ns | 6 ns | 0.13 | 216 B | 64 B |
| Build 100 paragraphs with `Append`, one element at a time | 3,009 ns | 2,523 ns | 0.84 | 36,888 B | 20,064 B |
| Read 1,000 children with `ChildElements[i]` | 733.1 µs | 5.1 µs | 0.01 | 0 B | 8,024 B |
| Go through 1,000 children backwards with `PreviousSibling` | 686.7 µs | 6.8 µs | 0.01 | 0 B | 0 B |
| Insert 1,000 paragraphs before the section properties | 688.4 µs | 12.4 µs | 0.02 | 88,176 B | 64,232 B |
| Find the 10,000 cells of a sheet with `Descendants<T>` | 309.1 µs | 173.5 µs | 0.56 | 192 B | 144 B |
| Find the runs of 100 paragraphs with `Descendants<T>` | 12.7 µs | 7.3 µs | 0.57 | 19,200 B | 14,400 B |
| Build and write 100 paragraphs | 102.5 µs | 64.3 µs | 0.63 | 141,056 B | 68,192 B |

Every time in this table was lower in all three processes. Reading children by index allocates here, because the first read after the children change makes an array of them.

Measured on 2026-12-28 with commit `4a5351ce`, against `DocumentFormat.OpenXml` 3.5.1 from NuGet. That is upstream's latest release, and doesn't have the 40 later commits that are in this fork. This fork used its net11.0 build and upstream's package its net10.0 build, on .NET 11.0.1, on Windows 11 with an AMD Ryzen 9 5900X. The times are averages over three processes for each library, or 20 for first use. To measure again:

```bash
dotnet run --project src/OfficeOpenXml.Benchmarks -c Release -- --filter "*Scenarios*"
```

The net472 build wasn't measured.

## Namespaces

`DocumentFormat.OpenXml` is now `OfficeOpenXml`, in every namespace that starts with it. For example, `DocumentFormat.OpenXml.Wordprocessing` is now `OfficeOpenXml.Wordprocessing`. The rest of each namespace is the same, and so are the type names.

[EPPlus](https://github.com/EPPlusSoftware/EPPlus) also uses the `OfficeOpenXml` namespace, so some type names could be ambiguous in a project that uses both.

## Added APIs

These come from [OpenXmlKit](https://github.com/Papyrine/OpenXmlKit), which was built on upstream's package and is now part of this library:

- **`OfficeOpenXml.Word`** builds and reads Word documents, on top of the elements in `OfficeOpenXml.Wordprocessing`. See [Word.md](Word.md).
- **`OfficeOpenXml.Streaming`** writes docx, xlsx and pptx files to streams that can't seek. It isn't in the net472 assembly. See [Streaming.md](Streaming.md).
- **`OfficeOpenXml.XmlChars`** removes the characters that XML doesn't allow from text.

The overloads of `Color.TryParse`, `Color.TryParseArgb` and `XmlChars.Strip` that take a `ReadOnlySpan<char>` aren't in the net472 assembly.

`OpenXmlElement.Append(OpenXmlElement)` is from upstream's pull request [#2173](https://github.com/dotnet/Open-XML-SDK/pull/2173), which isn't merged there. Calls with one element use it without a change to the code, and no longer create an array. `Append(null)` no longer compiles, because `null` can now be an element or an array. It did nothing, so remove the call, or cast `null` to `OpenXmlElement?`.

`OpenXmlAttribute`, `IdPartPair` and `FeatureEventArgs` are records. They compare the same as before, and `ToString` now shows what is in them, such as `w:val="1"` for an attribute. Upstream's gives the name of the type.

The package also has an MSBuild file, `OfficeOpenXml.props`. It does nothing unless a project sets `OfficeOpenXmlAliases`, which adds [aliases for the types in `OfficeOpenXml.Word`](Word.md#name-collisions).

## Removed APIs

One, on the frameworks that are still supported: the constructor of `ValidationErrorInfo` is now internal. Its properties can only be set by the library, so an instance made elsewhere was always empty, and its `Id` was null although its type says it can't be.

Apart from that, the namespaces and the added APIs, the net10.0 assembly has the same public API as upstream's four net10.0 assemblies together. The net11.0 assembly is built from the same code as the net10.0 one. The net472 assembly has the same as upstream's four net46 assemblies, which are the ones net472 apps get from upstream.

Some parameters that already accepted null are now also marked as nullable, such as the attributes and namespace declarations of `OpenXmlWriter.WriteStartElement`, the namespace of `OpenXmlElement.GetAttribute`, and the part of `DeletePart`. What they do with null is the same. `RemoveChild` and `ReplaceChild` are marked as returning null only when the child to remove or replace is null, so the compiler only warns about using their result when that child can be null. Upstream's attributes name the wrong parameter, so with its packages `RemoveChild` always seems able to return null, and `ReplaceChild` on an `OpenXmlElement` never does. A class that overrides one of them, such as one that derives from `OpenXmlWriter`, gets a nullable warning until its parameters are marked as nullable too.

The parent that `AddAlternativeFormatImportPart` takes is no longer marked as nullable. Upstream allows null in the overload with a `PartTypeInfo`, and then throws.

A parameter that isn't marked as nullable is no longer checked for null, because the compiler already warns about passing null to it in a project that has nullable enabled. Upstream throws an `ArgumentNullException`, or an `InvalidOperationException` when a null simple type is converted to its value, as in `bool bold = value` for a `BooleanValue`. Here null usually causes a `NullReferenceException`, but it can also go unnoticed until later, or have no effect. What the compiler can't warn about is still checked: parameters and properties that are marked as nullable but can't be set to null, such as `MainDocumentPart.Document`, and names and paths that can't be empty.

## Supported frameworks

| | Frameworks |
|---|---|
| This fork | net472, net10.0, net11.0 |
| Upstream | net35, net40, net46, netstandard2.0, net8.0, net10.0 (Framework also has net6.0) |

These can use upstream's packages but not this fork's:

- .NET Framework apps older than 4.7.2
- .NET apps older than .NET 10, including .NET 8 and 9
- Libraries that target .NET Standard

.NET versions after 11 use the net11.0 build. With upstream's packages, .NET 11 apps use the net10.0 build.

## Assembly sizes

Release build sizes in KB, built with the same settings and without debugging symbols. The net472 column compares with upstream's net46 build. The net11.0 assembly is the same size as the net10.0 one.

| Assembly | net472 | net10.0 |
|---|--:|--:|
| **This fork: OfficeOpenXml** | **8,030** | **8,080** |
| Upstream: all four | 8,698 | 8,577 |
| DocumentFormat.OpenXml | 7,894 | 7,786 |
| DocumentFormat.OpenXml.Framework | 455 | 455 |
| DocumentFormat.OpenXml.Features | 27 | 21 |
| DocumentFormat.OpenXml.Linq | 322 | 316 |

The assembly in the package also contains its symbols, which makes it 8,830 KB on net472 and 8,881 KB on net10.0. Apps published with native AOT don't include them.

[Squash](https://github.com/SimonCropp/Squash) makes it smaller, by trimming internal code that nothing uses, such as most of Polyfill. Without it, the assembly would be 8,850 KB on net472 and 8,771 KB on net10.0.

It is also smaller than upstream's main package with Framework, which that package brings in: by 319 KB on net472 and 161 KB on net10.0. `OfficeOpenXml.Word` and `OfficeOpenXml.Streaming` make up 273 KB of the assembly on net472, which only has the first of them, and 323 KB on net10.0.

### Documentation files

Each assembly comes with an XML file of its documentation comments, which editors show while typing. Sizes in KB. Upstream's are the files in its 3.5.1 packages, and the net11.0 file is the same size as the net10.0 one.

| Documentation file | net472 | net10.0 |
|---|--:|--:|
| **This fork: OfficeOpenXml.xml** | **7,051** | **7,097** |
| Upstream: all four | 20,013 | 19,990 |
| DocumentFormat.OpenXml.xml | 13,977 | 13,977 |
| DocumentFormat.OpenXml.Framework.xml | 536 | 534 |
| DocumentFormat.OpenXml.Features.xml | 20 | 9 |
| DocumentFormat.OpenXml.Linq.xml | 5,481 | 5,470 |

The file is smaller because the comments of the generated classes that only repeated the name of what they are on were removed or shortened, and the names in `OfficeOpenXml.Linq` have no comments. Upstream's list the parents, children and attributes of each name.

## Source and build

These don't affect the package, but matter when merging from upstream:

- Upstream's four library projects are combined in `src/OfficeOpenXml`. The test projects from `test`, the generator projects from `gen` and the solution are in `src` too.
- Nearly every library file differs, because of the namespaces and the [ProjectDefaults](https://github.com/SimonCropp/ProjectDefaults) code style, so expect merge conflicts. The style leaves out `private` and `internal` where they are the default, and any `using` that isn't needed. It uses collection expressions, such as `[1, 2]`.
- Internal types aren't in a namespace. Two were renamed because their names were then used twice: the `ElementState` struct is `ElementMetadataState`, and the validation `OpenXmlElementExtensionMethods` is `OpenXmlElementMCExtensionMethods`.
- `data/` is the same as upstream's, so it still has their namespaces. The generator changes them as it reads the files, and corrects the wrong rules.
- Upstream's own versions of newer .NET APIs, in `src/common`, are replaced by Polyfill.
- `OfficeOpenXml.Word` and `OfficeOpenXml.Streaming` are in the `Word` and `Streaming` folders of `src/OfficeOpenXml`. Upstream has nothing there, so they don't conflict.
- Upstream tests that import `OfficeOpenXml.Wordprocessing` under the alias `Word` need another name for it, because `Word` is now also a namespace.
- Upstream's `samples` projects are now tests, in the `Samples` folder of `src/OfficeOpenXml.Tests`. The document task sample made an invalid file, which is fixed.
- Tests use TUnit instead of xunit, so upstream's new tests need converting. Many of them compare with [Verify](https://github.com/VerifyTests/Verify) snapshots.
- Tests aren't in a namespace, apart from the ones in `Samples` and `Snippets`. Some classes were renamed because their names were then used twice: `TestEntities` in the conformance tests now starts with what it tests, such as `ThemeTestEntities`, `DocumentTests` is `DocumentTypeTests` in `Packaging` and `DocumentElementTests` in `Wordprocessing`, and the `OpenXmlPartTests` outside `Framework` is `PartStreamTests`.
- Upstream's tests build 16 of their documents with large generated classes, most of them named `GeneratedDocument`. Here those documents are files, in `src/OfficeOpenXml.Tests.Assets/assets/Generated`, and the classes are deleted. When upstream changes one of the classes, make the file again.
- Building needs the .NET 11 SDK.
