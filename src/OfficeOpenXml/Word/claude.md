# OfficeOpenXml.Word

An API for building and reading Word documents, on top of the element classes in `OfficeOpenXml.Wordprocessing`. The user docs are in [docs/Word.md](/docs/Word.md). It was the OpenXmlKit library.

Tests are in `src/OfficeOpenXml.Tests/Word`. `DocumentAssert.IsValid` runs `OpenXmlValidator` on what they build.


## Names and aliases

Public types are unprefixed (`Document`, `Paragraph`, `Table`, `Font`). `OfficeOpenXml.Wordprocessing` has the same names, so a project that imports both opts into prefixed aliases by setting `OfficeOpenXmlAliases` to `W` or `Word`.

- `buildTransitive/OfficeOpenXml.props` has the aliases, and is written by `AliasPropsTests`. After adding a public type, run the tests and commit the changed file.
- The files here reach the element classes through `using W = OfficeOpenXml.Wordprocessing;`, for the same reason.
- `Length`, `Toggle` and `Width` are in this namespace, not the root one, because `Wordprocessing` and `Charts` also have a `Width`.


## Properties are assigned, never appended

**Fill in properties elements through their typed properties, never through `Append`.**

Word treats a properties element whose children are out of schema order as a corrupt document. It offers to repair it, and repairing strips the formatting. Assigning a typed property (`properties.Bold = new()`) goes through `OpenXmlCompositeElement.SetElement`, which puts the child at its schema position. `Append` keeps the order the calls were made in. `SchemaOrderTests` pins this.

Two places can't use typed properties, and say so in a comment:

- `Table.Flush`: `tblPr` and `tblGrid` are ordinary children of `w:tbl`, so they are removed and prepended in reverse. **`tblPr` is required**, so an empty one is written even when the table has no formatting. Without it, the validator's complaint is about `tblGrid`, not the missing element.
- `Section.Reference`: header and footer references can repeat, and must come first in `sectPr`.


### SchemaOrder

Some elements have no typed property to assign, so `SchemaOrder.Place` looks up where the child goes:

- An element whose schema type is a choice has no typed children. `sectPr` is one, because header and footer references repeat.
- The generator stops adding typed properties partway through a long sequence. `w:settings` has 103 children and typed properties for the first 21.

`SchemaOrder.Table.cs` is written by `SchemaOrderTests.ShippedTableIsUpToDate`, from the schemas in `data/`. It reads them with the generator's code, so that `SchemaCorrections` applies to the table too. `TheTableAgreesWithTheTypedProperties` compares it with where the typed properties put each child.

- Containers that inherit children from another element are left out, because their bases aren't all in the schema data. `Place` appends to a container that isn't in the table.
- `Place` positions the child it is given. It doesn't sort the ones that are already there.


## Building and reading are separate

They share only the enums and the primitives:

- **Build**: `Document.Create` and `Document.OpenForAppend`, then `Body`, `Paragraph`, `Run`, `Table`, `Row` and `Cell`. Content goes in and nothing comes back out, so these have no properties that list what they contain.
- **Read**: `DocumentView.Open`, or `DocumentView.Of` a document that is being built, then the `*View` types. They are `readonly struct`s over the elements, with nothing cached and nothing to flush. The exception is `StylesView`, a class that remembers the styles it has found, because resolving the formatting of a paragraph looks up several. It checks each one before using it again, so changes to the elements still show.

One type for both would make `Open(...).Body.Paragraphs.First().AddBookmark(...)` compile, although changing existing content isn't supported. `OpenModeTests` checks that the members that would allow it aren't there.

**Anything the build API can write, the read API can read back.** `ReadContentTests` writes with one and reads with the other.

Formatting is shared through interfaces: `IFontView`, `IParagraphFormatView` and the rest have the same properties as `Font` and friends, without the setters. Properties that return another format object need an explicit implementation (`IShadingView IFontView.Shading => Shading;`).


## Formatting is written on Flush

Content elements go into the tree as they are added. Formatting doesn't, because callers set it after creating the wrapper: each wrapper holds a format object, and rebuilds its properties element in `Flush()`. Every wrapper owns the ones it created, and `Flush()` goes down through them from `Document.Flush()`, which `Save` and `ToArray` call.

Flushing twice gives the same result, because properties are rebuilt rather than patched.

**Anything that hands out a container has to keep it.** The elements are in the tree either way, so a forgotten wrapper gives a document that looks right until its formatting is checked. `Document` keeps every `Section`, including ones that `AddSection` has moved past, and every footnote body. Each `Section` keeps its headers and footers. `HeaderFooterTests` and `FootnoteTests` pin this.

This is also why changing existing content can't be added by flushing a view: rebuilding the properties of a paragraph from a template would drop whatever the format classes don't cover, such as `framePr`.


## New documents

- **`Document.Create` states the defaults.** Without `docDefaults`, Word 16 uses 12pt with 8pt after and a line of 278/240, in the body font of the theme, which is Aptos without a theme part. Other viewers pick something else. `NewDocumentDefaults` writes that size and spacing, but with Calibri, Word's default font before Aptos. The headings in `BuiltInStyleDefinitions` are from then too, with Calibri Light, so change both together. East Asian and complex-script text use theme fonts, because that is Word's fallback, and naming a font there moves the text to Times New Roman.
- Word fills in the character and paragraph halves separately, and only when they are missing. An `rPrDefault` without a size is 10pt, and one without a font is Times New Roman. So `Styles.SetDefaults` merges onto what is there.
- **That merge works on elements, not format objects** (`PropertiesOverlay`), because `Font` has no theme font references and would drop them. Most children replace the one with the same name. `rFonts`, `lang`, `u`, `spacing` and `ind` merge attribute by attribute, and setting an attribute removes the ones Word would use instead of it: `ascii` removes `asciiTheme`, `after` removes `afterAutospacing` and `afterLines`, and `firstLine` removes `hanging`.
- **The settings part has `compatibilityMode` 15**, or Word opens the document in Word 2007 mode. Add anything else to the settings with `SchemaOrder.Place`.
- `OpenForAppend` writes none of this, because a template's own settings should apply.
- **Relationship ids are fixed** (`rStyles`, `rNumbering`, `rImage{n}`) or counted by the package (`R{n}`, for links, headers and footers), so the same calls give the same file, byte for byte. `DeterminismTests` pins it.
- **Fixed ids still have to be free.** `rImage{n}` skips the ids that the part already uses, and drawing ids continue after the largest one in the document. Otherwise a picture added to an opened document replaces one that was there. `ImageIdTests` pins both.


## Things that go wrong without an error

- **A relationship belongs to the part that the content is in.** A picture or link in a header needs its relationship on the header part. `AddImage` and `AddLink` use `PartRelationships.OwnerOf`. Content built on its own has no part yet, so it registers with the main part, and `PartRelationships.MoveInto` moves the relationship when the content is appended. Every method that appends content has to call it.
- **`MoveInto` takes an id that the part already has for the right one**, so the id of a link has to be free in every part. The package counts on from the ids it has read, so `AddLinkRelationship` reads those of all parts before the first link.
- **Characters that XML forbids** are left out on `Save`. `XmlChars.Strip` is applied to every string that becomes a `w:t`, so that the element has the text that is written.
- **The empty paragraph after a table is provisional.** Two tables in a row are read as one, and a document can't end with a table. `BlockAppender` adds the paragraph, and removes it again if a paragraph is appended next. It never removes one that the caller added. Everything that holds block content appends through it, including `Cell`, which isn't a `BlockContainer`. `TableSeparatorTests` and `NestedTableTests` pin the rules.
- **Children only know the one after them**, so `InsertBefore`, `PreviousSibling` and removing any child but the first have to search. The search continues where the last one ended (`OpenXmlCompositeElement.GetChildBefore`), so adding many blocks in front of the section properties is as fast as appending them. Looking for a child by its type still starts at the first one, which is why `Body.Insert` only looks at the last. `BlockOrderTests` pins the order.
- **A cell must contain a paragraph and must not end with a table.** `Cell.Flush` repairs both. `Cell.Container` skips the repair, because the cursor builder writes into the cell after opening it.
- **`tblLook` isn't valid in a style's `tblPr`**, which is why `TableFormat.ToStyleProperties` exists beside `ToProperties`.
- **A first-page or even-page header needs a flag** (`titlePg` or `evenAndOddHeaders`), or Word keeps it and never shows it. `Section.AddHeader` sets it. The second one is for the whole document, so it goes in the settings part.
- **Several references can use one header part.** `Body.AddSection` copies the current references to the new section. Replacing a header only deletes the old part once no `sectPr` refers to it.
- **Bookmark names** can only have letters, digits and underscores, have to start with a letter, and have at most 40 characters. Word drops others without a warning. `Bookmarks.Sanitise` can turn different titles into the same name, so make names from positions where they have to be unique.
- **`ParagraphView.Text` includes the runs inside hyperlinks**, and `Runs` only has the direct children. `BlockContainerView.Text` includes tables. `TextTests` pins both.
- **Cell margins are written as `w:start` and `w:end`**, the form Office has used since 2010. Word reads both forms. At the table level, `w:left` can't be a percentage.
- **A conditional table style block can't have everything its format class can**, because the schema leaves out what belongs to content, such as `tcW` and `gridSpan`. `TableStyleConditional` throws on flush, so `Dispose` can throw too if the document wasn't saved.
- **Eight hex digits don't say where the alpha is.** Excel puts it first and CSS puts it last. `Color.TryParse` refuses them, and `Color.TryParseArgb` reads Excel's order.
- **Fields need a cached value**, or Word asks for permission to update them when the document is opened.


## Appending a document

`Document.Append` is in `Document.Append.cs`, and its code in `Merging/`. `DocumentAppender` clones the body of the source, changes every reference in the clone, adds what is referred to on the way, and hands the result to `SectionImporter`. The source is only read. The user docs list what can't be kept.

The steps have an order:

1. `SettingsImporter` and the background, only when the target has no content.
2. `Rewrite`, for the body and then for each header, footer, note and comment. `ThemeFlattener` comes first, because the other steps expect that what is left of the theme means the same in both documents.
3. `StyleImporter.Finish` and `CommentImporter.Finish`, once everything that is used is known.
4. `FollowNewNames`, for the fields, links and VML shapes that refer to something by a name that is different now. It can come after them, so this needs all of them.
5. `NamespaceImporter`, for text with prefixes in it.

When you add something that has an id, a name or a relationship, give it a free one from `UsedNames` or the part, by counting. `AppendEveryDocumentTests` appends each Word document in the test assets, also to itself. It compares text, formatting and page setup with the source, and fails when something refers to what isn't there. It doesn't compare pages. `AppendPageTests` in the HTML tests does for a few documents, with Morph.

### Styles

- **Word matches styles by name**, so `StyleImporter` does too. An id can be anything.
- A style is compared with what it is based on, after the differences between the documents are written into it. So one that an earlier append added is used again, and 50 documents with the same template don't add 50 copies.
- **The differences between `docDefaults` go into the styles at the bottom**, by `DefaultsDifference`. They can't go into the paragraph styles used in a table, because those outrank the table style and would undo its spacing. So a table gets a variant of the paragraph style without them, and its table style has them.
- **A numbered style that is reused gets its list on the paragraphs**, with the indent of the style. Otherwise headings of the appended document would continue the numbers of the first one.
- A paragraph without a style has the default one. When that differs, its name is written. The same goes for tables.

### What Word 16 does

All of this was checked in Word, mostly with small documents that differ in one thing. It isn't in the standard, or is different there.

Styles and defaults:

- The paragraph style named `Normal` is the default, also without `w:default`. The table style named `Normal Table` is always the one built into Word, whatever the document says about it. That one has cell margins of 5.4pt at the sides. Without a default table style, they are 0.5pt.
- Without a theme part, the theme is the current one of Office, with Aptos and its colours. Without `rPrDefault`, text is 12pt in the body font of the theme, with kerning and ligatures. An empty `rPrDefault` is Times New Roman 10pt.
- In the `tblCellMar` of a style, `w:left` and `w:right` are ignored when a style that it is based on has `w:start`.
- Each level of a list belongs to one style. If several refer to it, the others have no number. `numId` 0 on a paragraph also removes the indent of the list.

Sections:

- The last `sectPr` of the existing document moves into its last paragraph, so there is no blank page. `Paragraph.Flush` keeps it there. Only a document that ends with a table or content control gets another paragraph for it, 1pt high.
- A section without a header shows the one of the section before it. So the first appended section gets an empty one. An empty header still pushes the text down when it is further from the edge than the top margin, so its distance becomes 0.
- The space after a paragraph and the space before the next one overlap, also across sections and pages. `beforeAutospacing` adds nothing to the first paragraph of a document, and 14pt to the first one of a later section, so the first appended paragraph gets a space of 0.
- `footnotePr` in the settings is ignored, except for the separators. Only the one of a section counts.
- The separators are only used when the settings refer to them.
- A document without a `sectPr` has the page size of the computer. An empty `sectPr` is Letter.
- Whether the gutter is at the left or top depends on the orientation of the first section in the file.
- `w:lnNumType` with `continuous` also counts the lines of the sections before it.

Content:

- Indents in characters, such as `leftChars`, are as wide as the text of the default paragraph style. Only `firstLineChars` and `hangingChars` use the text of the paragraph. They are converted by `CharacterGrid`, because they outrank the ones in twips.
- `w:divId` refers to a block in the web settings. Word applies its margins and borders.
- What a chart leaves out depends on `AppVersion` in the properties of the document. `ChartDefaults` states it.
- Two VML shapes with the same id show the picture of the wrong object. But the standard shape types, such as `_x0000_t75`, have to keep theirs, and can only be there once in a part.
- Word calls the file corrupt for two references to one comment, an undeclared prefix in `mc:Ignorable` or `Requires`, an extension in `w:compat` that isn't ignorable, and a picture bullet with a renamed shape type.

### Known differences

These are rare, and not in the user docs:

- A section can have a header, but none for its first page, which then gets an empty one. If the header is further from the edge than the top margin, the text on that page starts lower. The distance can't become 0, because the real header uses it too.
- An empty last paragraph after a table has no height once it also ends a section. So a blank last page can disappear.
- Toggle properties, such as bold, turn each other off when both the defaults and a style have them. `DefaultsDifference` doesn't know that.
- A header that was added to the section of an empty document is dropped when a document is appended to it.


## Parsing text

Methods that parse text take a `ReadOnlySpan<char>`, and have an overload for `string`, because callers often have a slice of something longer. .NET Framework has no spans without another package, so only the `string` overload exists there. In those files, the `Characters` alias is whichever type the framework has.
