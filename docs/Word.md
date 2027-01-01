# Building and reading Word documents

`OfficeOpenXml.Word` is an API for building and reading Word documents without having to know the file
format in detail. It wraps the element classes in `OfficeOpenXml.Wordprocessing` rather than replacing
them, so anything it has no type for is still reachable, and it can be adopted a piece at a time.

To write a package to a target that cannot seek, such as an HTTP response, see
[streaming](Streaming.md).

This was `OpenXmlKit.Word` in the OpenXmlKit package. To move from that, see
[Upgrading from OpenXmlKit](UpgradeFromOpenXmlKit.md).


## Why

The element classes are a faithful projection of the file format, which makes them precise and makes
them hostile. Four things in particular cost time on every document:

**Schema child order is the caller's problem.** `w:rPr` has to list its children in the order the
schema declares — `rFonts`, `b`, `i`, `color`, `sz`, `u` — and a document that gets it wrong is one
Word calls corrupt, offers to repair, and repairs by stripping the formatting. Nothing catches it at
compile time. Every properties element here is built through the typed properties, which place
each child at its schema position, so the ordering is not something a caller can get wrong.

**Five unit scales, stringly typed.** Twips for page geometry, half-points for font size,
*eighths* of a point for border widths, EMUs for drawings, fiftieths of a percent for table widths —
variously `string`, `int`, `uint` and `StringValue`. A [`Length`](/src/OfficeOpenXml/Word/Length.cs) carries a
distance and converts on the way out, so `Size = 12` is twelve points and a half-point border is
`Length.FromPoints(0.5)`.

**Toggle properties cannot be turned off.** `new Bold()` means on; there is no way to say
"explicitly not bold" against a bold paragraph style without knowing to write `w:val="0"`.
[`Toggle`](/src/OfficeOpenXml/Word/Toggle.cs) has three states — on, off, and say-nothing — so a run inside a
bold style can be un-bolded, and an untouched font writes nothing at all.

**Built-in styles are absent from generated documents.** Word carries `TableGrid`, `Normal`,
`Heading1` and the rest at application level, and only writes them into a document when a user
inserts something that uses them. A document built in code names a style that is not there and
renders unstyled. `Styles.EnsureBuiltIn(BuiltInStyle.TableGrid)` writes Word's own definition,
brings the styles it depends on, and leaves an existing definition alone.


## Usage

Two ways to build, and they compose. The nested one suits a self-contained fragment:

<!-- snippet: NestedBuilder -->
<a id='snippet-NestedBuilder'></a>
```cs
using var document = Document.Create();

document.Body.AddTable(
    _ => _
        .Style("TableGrid")
        .Width(Width.Percent(100))
        .Row(
            _ => _
                .Cell(Width.Percent(22), _ => _.AddParagraph(_ => _.Bold("Source")))
                .Cell(Width.Percent(78), "Budget paper 2")));

var bytes = document.ToArray();
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L14-L29' title='Snippet source file'>snippet source</a> | <a href='#snippet-NestedBuilder' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The cursor suits a document written front to back:

<!-- snippet: CursorBuilder -->
<a id='snippet-CursorBuilder'></a>
```cs
using var document = Document.Create();
var builder = document.Builder;

builder.Heading(1, "Delivery update");
builder.Writeln("The commitment is on schedule.");

using (builder.PushFormatting())
{
    builder.Font.Bold = true;
    builder.Writeln("This paragraph is bold.");
}

using (builder.Table())
using (builder.Row())
{
    builder.InsertCell();
    builder.Write("A");
    builder.InsertCell();
    builder.Write("B");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L39-L62' title='Snippet source file'>snippet source</a> | <a href='#snippet-CursorBuilder' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`PushFormatting` scopes character, paragraph, cell, row and table formatting together, and every
paired start and end — table, row, bookmark — is a `using` block, so neither can be left unbalanced.


## Reading

Reading is a separate API, not the same one with the setters hidden. `DocumentView.Open` gives back
views — `ParagraphView`, `RunView`, `TableView` — which are lazy projections over the elements and
have no way to change what they are looking at:

<!-- snippet: Reading -->
<a id='snippet-Reading'></a>
```cs
using var document = DocumentView.Open(source);

foreach (var paragraph in document.Body.Paragraphs)
{
    Console.WriteLine(paragraph.Text);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L74-L83' title='Snippet source file'>snippet source</a> | <a href='#snippet-Reading' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The part worth knowing about is the resolver, which answers what formatting *applies* rather than
what is written:

<!-- snippet: ResolvingFormatting -->
<a id='snippet-ResolvingFormatting'></a>
```cs
var font = document.Formatting.FontFor(run, paragraph, tableStyleId: "Branded");
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L100-L104' title='Snippet source file'>snippet source</a> | <a href='#snippet-ResolvingFormatting' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content that is not plain text is reachable too — a link resolves back to the address it points at,
a field to its instruction and cached value, and a list paragraph to the marker the numbering
actually draws for it:

<!-- snippet: ReadingContent -->
<a id='snippet-ReadingContent'></a>
```cs
// A link, with the relationship resolved back to the address it points at.
var link = paragraphs[0].Hyperlinks.Single();
Console.WriteLine($"{link.Text} -> {link.Url}");

// A field, with the instruction and the value Word cached for it.
var field = paragraphs[1].Fields.Single();
Console.WriteLine($"{field.Code} = {field.Value}");

// A list paragraph says only which list it is in and how deep; the numbering says what
// that actually draws.
var level = document.Numbering.LevelFor(paragraphs[2].List!.Value)!;
Console.WriteLine($"{level.Format} in {level.Font.Name}");
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L123-L138' title='Snippet source file'>snippet source</a> | <a href='#snippet-ReadingContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Each of those is its own view: `HyperlinkView` resolves the relationship back to the address, and
against the part the link actually lives in, so a link in a header works; `FieldView` carries the
instruction and the cached result, reading both the simple field and the five-run complex form;
`NumberingView` turns a numbering id into the level it draws. `RunView.Image` gives an `ImageView`
with the drawn size, the alternative text and the encoded bytes, and `DocumentView.Footnotes` gives
`FootnoteView`s — the notes themselves rather than just the reference marks.

`DocumentView.Body` is only one of the places text lives. `DocumentView.Containers` walks all of
them — body, headers, footers, footnotes, endnotes — which is what anything searching or extracting
across a whole document needs. Reading only the body reports a letterhead's contact block and every
footnote as absent.

`FontFor` returns an `IFontView`, and it walks the cascade in the order the format defines — document defaults, table style, paragraph
style with its `basedOn` chain, character style, then direct formatting. That order is where most
Word surprises come from, and one in particular: **a paragraph style outranks a table style**, so
branding a table's font through its table style alone silently loses to whatever `Normal` says.


## Appending another document

`Document.Append` adds the whole of another document to the end of this one:

<!-- snippet: AppendingADocument -->
<a id='snippet-AppendingADocument'></a>
```cs
using var document = Document.OpenForAppend(letter);

using (var source = DocumentView.Open(report))
{
    document.Append(source);
}

// Anything added after this goes below the report.
document.Body.Paragraph("End of the report.");

var merged = document.ToArray();
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L194-L208' title='Snippet source file'>snippet source</a> | <a href='#snippet-AppendingADocument' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Each document looks in the merged file as it did on its own:

- **Pages.** Every section keeps its page size, orientation, margins, columns, borders, headers and
  footers. A document without headers doesn't get the ones of the document before it.
- **Styles.** A style that is the same in both is used for both. One that differs is added under a new
  name, such as `heading 1 (2)`. Only styles that are used are added.
- **Fonts, spacing and colours.** The default font and spacing and the theme are stored once per
  document. Where they differ, the values are written into the added styles and content. Embedded
  fonts are copied.
- **Lists** start at their own first number. So do numbered headings.
- **Pictures, charts, SmartArt, embedded objects, links, footnotes, endnotes, comments and tracked
  changes** come along, with new ids where theirs are taken. A bookmark whose name is taken is
  renamed, and so are the links and fields that refer to it.

The appended document is only read. It can be a `DocumentView.Of` a document that is still being
built. To start with an empty document, append to a `Document.Create()`, which leaves no blank first
page.

`AppendOptions` changes how a document is added:

<!-- snippet: AppendingWithOptions -->
<a id='snippet-AppendingWithOptions'></a>
```cs
using var document = Document.Create();

foreach (var chapter in chapters)
{
    using var source = DocumentView.Open(chapter);
    document.Append(
        source,
        new()
        {
            Start = SectionStart.OddPage,
            Styles = AppendStyles.UseExisting,
            RestartPageNumbers = true
        });
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L221-L238' title='Snippet source file'>snippet source</a> | <a href='#snippet-AppendingWithOptions' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

| | |
|---|---|
| `Start` | Where the document begins: on the next page, which is the default, on the next odd or even page, or on the same page. |
| `Styles` | `KeepLook`, the default, is described above. `UseExisting` gives the added document the look of the existing one. Styles are matched by name, and only missing ones are added. |
| `RestartPageNumbers` | Starts the page numbers at 1. By default they run on, unless the document states where its own start. |

### What is shared after that

Word has one of these for the whole file, so the first document's apply:

- The compatibility mode and its flags. So a document in Word 2007 mode can look slightly different
  once it is added to one in the current mode.
- The distance of the default tab stops, mirrored margins, hyphenation, and the line breaking and
  punctuation rules of East Asian text.
- The background colour of the page, and the font of line numbers.
- The document properties, such as the title, and macros.

An empty document takes these from the first one that is appended, apart from the compatibility mode,
the font of line numbers, the properties and macros.

Some content changes with the document that it is in:

- The total number of pages, captions and the numbers of footnotes and endnotes run on. Line numbers
  start again.
- The lines above footnotes and endnotes are the ones of the first document that has notes.
- Updating a table of contents in Word makes it cover the whole merged document.
- Content controls keep their text, but lose the link to their data.
- Word adds an empty page where page numbers restart after an odd page, if the document has different
  headers for odd and even pages.
- A shape that gets its outline, fill or shadow from the theme keeps its colours, but the effects are
  those of the first document's theme.


## Table styles

A table style is mostly its conditional blocks: the whole-table formatting is the base, and the
header row, the banding and the corner cells are laid over it. Which of them a given table honours
is that table's own `Look`.

<!-- snippet: TableStyles -->
<a id='snippet-TableStyles'></a>
```cs
document.Styles.Add(
    StyleKind.Table,
    "Branded",
    "Branded",
    style =>
    {
        style.TableFormat.Borders.SetAll(BorderStyle.Single, Length.FromPoints(0.5));

        // What makes a table style a table style: the header row and the banding are
        // conditional blocks over the whole-table formatting above.
        style.Conditional(
            TableStyleArea.FirstRow,
            _ =>
            {
                _.Font.Bold = true;
                _.CellFormat.Shading.BackgroundColor = Color.FromRgb(0x223344);
            });
        style.Conditional(
            TableStyleArea.Band1Horizontal,
            _ => _.CellFormat.Shading.BackgroundColor = Color.FromRgb(0xEEEEEE));
    });

document.Body.AddTable(
    table =>
    {
        table.Style("Branded");
        table.Formatting(_ => _.Caption = "Commitment details");
        table.HeaderRow("Source", "Amount");
        table.Row("Grant", "1,200");
    });
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L150-L183' title='Snippet source file'>snippet source</a> | <a href='#snippet-TableStyles' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Each block is a `TableStyleConditional`, and reading one back is `StyleView.ConditionalFormats`.

The schema narrows each block — a conditional override carries no style reference, no table width
and no cell span, because those belong to the content rather than to the style. Stating one throws
rather than being dropped on the way out, since a dropped child is a style that silently does less
than it says.


## Colours

`Color` reads `#RRGGBB`, `RRGGBB`, `#RGB` and the literal `auto`, and carries theme slots as well as
fixed values, so `Color.FromTheme(ThemeColor.Accent1)` follows the template rather than pinning a
value.

Eight hex digits are the one thing it will not read, and deliberately. Excel writes `AARRGGBB` with
the alpha first; CSS's eight-digit form is `RRGGBBAA` with the alpha last. Nothing in the string
says which, so reading one as the other silently swaps a colour channel for the alpha. The order is
stated by choosing the method:

| | |
|---|---|
| `Color.TryParse` | three or six digits, and `auto`. Refuses eight. |
| `Color.TryParseArgb` | Excel's alpha-first eight, plus everything above. |
| `Color.ToArgbHex()` | the eight-digit form back out, or null for `auto` and for a theme slot. |

The alpha is checked and then dropped: Word's colours are opaque, so a half-transparent value comes
out solid.


## Things this handles for you

Each of these is a way to produce a document that opens wrong.

- **Characters XML forbids.** Most C0 controls and unpaired surrogates cannot appear in an XML
  document at all. Every string the build API turns into a `w:t` goes through `XmlChars.Strip`
  first, so the element has the text that is written, and that is public for anything writing parts
  of its own. Saving leaves out any that were added in another way.
- **A `MemoryStream` over a byte array is not expandable**, so the obvious
  `Document.OpenForAppend(new MemoryStream(bytes))` fails on the first write with a message that
  never mentions the array. `OpenForAppend(byte[])` exists so a template loaded from bytes just
  works.
- **Proofing language.** Unstated, Word proofs generated text in whatever language the reader's
  copy is set to, so a document written on one machine can open covered in red on another.
  `Font.Language` states it; `Font.NoProof` is the other half, for text that is not prose.
- **Table alternative text.** `TableFormat.Caption` and `Description` are what a screen reader
  announces, and what an accessibility standard asks for.
- **Ragged tables.** Every row shares the table's one grid, so a row that starts part-way across
  states the gap rather than carrying placeholder cells — `RowFormat.GridBefore` with
  `WidthBefore`, and the matching pair at the other end.
- **Bookmark names.** Word takes only letters, digits and underscores, must start with a letter,
  and caps at forty characters. A name that breaks the rules is dropped without a warning and every
  cross-reference to it renders as an error. `Bookmarks.Sanitise` handles the mechanical part.
- **Built-in styles.** Word carries `TableGrid`, `Heading1` and the rest at application level and
  only writes them into a document when a user inserts something that uses them, so a generated
  document that names one renders unstyled. `Styles.EnsureBuiltIn` supplies the definitions.
- **Document defaults.** A document that states no `docDefaults` is laid out with whatever each
  viewer substitutes, and they disagree. Word 16 uses 12pt text with 8pt after every paragraph and
  a 1.16 line, in the body font of the theme, or Aptos when the document has no theme. Other
  renderers pick other values. `Document.Create` writes Word's size and spacing out, but with
  Calibri, which was Word's default font before Aptos. So the font of a document doesn't depend on
  what opens it. `Styles.SetDefaults` merges what it is given onto those values and keeps the rest,
  so setting only the size keeps Calibri, and setting only the space after keeps the 1.16 line.
  Replacing would undo the point of writing them: a font default with a size and no face is Times
  New Roman in Word, and one with a face and no size is 10pt.
- **Compatibility mode.** Without a settings part that says otherwise, Word opens a document in
  Word 2007 compatibility mode, with the newer layout switched off and "Compatibility Mode" in the
  title bar. `Document.Create` writes `compatibilityMode` 15. `Document.OpenForAppend` writes
  neither this nor the defaults, because a template's own settings are what appended content
  should inherit.
- **The paragraph after a table.** Two tables with nothing between them are read as one, and a
  document must not end on a table, so a table is followed by an empty paragraph. That paragraph
  stays only until something takes its place. A paragraph appended next replaces it, so a heading
  under a table does not sit a blank line lower. Another table, or the end of the container, keeps
  it. A raw `w:tbl` passed to `AppendElement` is handled the same way, and an empty paragraph you
  add yourself is never removed. A table nested in a cell gets the same treatment, so two in a row
  stay two tables.
- **The same bytes each time.** The same calls write the same file, so two runs can be compared
  byte for byte. Only what the content itself has, such as the current date, still differs. So do
  files written on .NET and on .NET Framework, because they compress differently.


## Name collisions

The types have the names they should have — `Paragraph`, `Table`, `Font`, `Style` — and those are the
names `OfficeOpenXml.Wordprocessing` already uses. A project importing both
gets an ambiguous reference on every one.

If your project does not import `OfficeOpenXml.Wordprocessing`, there is nothing to do: `using OfficeOpenXml.Word;`
and the names read as they should. If it does, opt into prefixed aliases instead:

```xml
<PropertyGroup>
  <OfficeOpenXmlAliases>W</OfficeOpenXmlAliases>
</PropertyGroup>
```

That gives `WParagraph`, `WTable`, `WFont` alongside the names in `OfficeOpenXml.Wordprocessing`. Use `Word` for
`WordParagraph` instead. In alias mode, do **not** also import `OfficeOpenXml.Word` — an alias avoids
the ambiguity by keeping the bare names out of scope, and importing the namespace puts them back.

The alias list is generated from the public API and checked by a test, so it cannot go stale.


## Escape hatch

Every wrapper exposes the element underneath, and every container takes a raw element back:

<!-- snippet: EscapeHatch -->
<a id='snippet-EscapeHatch'></a>
```cs
// The w:tbl element, to hand to code that has not migrated yet.
var raw = table.ToOpenXml();

using var document = Document.Create();
document.Body.AppendElement(raw);
```
<sup><a href='/src/OfficeOpenXml.Tests/Word/WordSamples.cs#L250-L258' title='Snippet source file'>snippet source</a> | <a href='#snippet-EscapeHatch' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This is deliberate and load-bearing. A library that adopts this does so a piece at a time,
and code that hands raw elements across a boundary has to keep working while it does.


## What it does not do

**Modify an existing document.** There are three ways in, and their types say what they do:

| | | |
|---|---|---|
| `Document.Create()` | `Document` | A new document, stating its default font and spacing, and compatibility mode. |
| `Document.OpenForAppend(...)` | `Document` | An existing one, to add content to — a branded template, typically, whose styles, headers and page setup the new content inherits. |
| `DocumentView.Open(...)` | `DocumentView` | An existing one, to read. |

What is missing is changing content that is already there, and it is missing at the type level
rather than by convention. A `Document` has nothing to enumerate — no `Body.Paragraphs`, no
`Table.Rows` — so there is no way to reach the content already in a file through the building API.
A `ParagraphView` has no `AddRun`, no `AddBookmark`, and its formatting is `IParagraphFormatView`,
which has no setters. So this does not compile, which is the whole point:

```cs
using var document = DocumentView.Open(bytes);
document.Body.Paragraphs.First().AddBookmark(...);   // no such method
document.Body.Paragraphs.First().Format.Alignment = ParagraphAlignment.Center;  // no setter
```

To inspect a document while building it, take a view of it: `DocumentView.Of(document)`.

**Charts, content controls, and OLE.** These have no types of their own here, but the elements can be added
through the escape hatch.
