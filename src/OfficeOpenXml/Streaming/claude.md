# OfficeOpenXml.Streaming

A forward-only writer for docx, xlsx and pptx packages. The user docs are in [docs/Streaming.md](/docs/Streaming.md). It was part of the OpenXmlKit library, and OpenXmlStreaming before that.

It shares nothing with `OfficeOpenXml.Word`. It takes ordinary elements, and writes each part once. A `Word.Document` can't be written through it, because its formatting is only written when it is saved, and by then the whole package is in memory.

**It isn't in the net472 build** (`Compile Remove` in the csproj), because it needs `ZipArchive.DisposeAsync` and `Stream.DisposeAsync`. That is why the aliases in `buildTransitive` leave it out: an alias for a type that isn't there breaks the build of every project that uses them.


## The package writer

- `OpenXmlPackageWriter` writes the zip through `ZipArchive` in `Create` mode, which doesn't seek back. `[Content_Types].xml` and `_rels/.rels` go last, on dispose.
- Create entries with `OpenXmlPackageWriter.CreateEntry`, which gives them a fixed time. `ZipArchive` uses the current one, and the same package would be different each time.
- `BufferedWriteStream` sits between that and the target. `ZipArchive` only writes synchronously, so the asynchronous methods set `Hold`, which grows the buffer instead of passing it on, and send it with `PushAsync` afterwards. It overrides `WriteAsync` as well as `Write`, because the base implementation falls back to the synchronous one.
- **`BufferedWriteStream.Flush` does nothing, and has to.** `XmlWriter` and `ZipArchive` call it at the end of every part, so passing it on would be a synchronous write to the target, which ASP.NET Core refuses. `AsyncOnlyTargetTests` pins that.
- Its array is rented from `ArrayPool<byte>.Shared` and **isn't returned after a failure**, because a cancelled write can still be reading it. The pool rounds the length up, so the buffer is emptied at the size that was asked for, not at the length of the array.
- **The asynchronous methods write to the target asynchronously, but serialize synchronously**, because elements can only do that. Each one runs its synchronous counterpart through `OpenXmlPackageWriter.WriteAsync`, so there is one implementation of each part.
- **Elements are written through `XmlDOMTextWriter`, not a plain `XmlWriter`.** It is what saving a document uses. An element with empty text writes an empty string, which makes a plain `XmlWriter` write `<t></t>`, and this one drops it, so the result is `<t />`. A streamed part is then the same as a saved one.


## The builders

- They choose the part URIs and ids. The workbook and presentation builders write their main part on dispose. **`StreamingWordDocumentBuilder.WriteDocument` is a separate call**, because only the caller can write a body that refers to the header and footer ids.
- **They don't finish a file that Office won't open.** A worksheet name that Excel refuses throws, because all Excel says is that the file is corrupt. A workbook without worksheets, or a document without `WriteDocument`, gets an empty one on dispose. Throwing there could replace the exception that caused it.
- Worksheet names are compared ignoring case only. Excel also refuses `ß` beside `ss`, but no .NET comparison matches what it does. The invariant culture refuses `m²` beside `m2`, which Excel accepts.
- **A slide layout needs a relationship back to its slide master.** The validator doesn't notice when it is missing, but PowerPoint says that the file is corrupt. `PresentationAssert` checks it.


## Worksheets written row by row

- `AddWorksheet` with rows writes the root element and `sheetData` itself (`WorksheetXml`), because an element can only be written whole. `WorksheetRowsTests` compares the result with the same rows written as one element. The asynchronous version keeps `Hold` on and pushes between rows.
- **`WorksheetXml` reads what goes after the rows once they are written, and throws if what went before them has changed.** Otherwise a filter or merged cells added while the rows are enumerated would be missing from the file. It compares a description of the elements, not their `OuterXml`, which would create an `XmlWriter` for each one.
- `StreamingSpreadsheetDocument` is an ordinary `SpreadsheetDocument` in memory. Its worksheets are written to the target row by row, and the rest of its package is copied in at the end, so new kinds of parts need nothing here.
- **Its `CompleteAsync` finishes the file and its dispose doesn't**, unlike the builders. After an exception, rows have been written that make no sense without the ones that never came. The document is created with `autoSave` off, because saving on dispose could throw over that exception.
- **Rows that are held are written after the start tags of their worksheet, which are then dropped.** The namespaces have to be in scope, or every row would declare them.


## Tests

They are in `src/OfficeOpenXml.Tests/Streaming`. The snapshots of the packages use [Verify.OfficeOpenXml](https://github.com/VerifyTests/Verify.OfficeOpenXml), which is built on the released `OfficeOpenXml` package, and runs against the build of this repository. Dispose the writer before verifying its stream, in an explicit `await using (...) { }` block, or the package isn't finished.
