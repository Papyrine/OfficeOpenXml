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

- **`Document.Create` states Word's defaults.** Without `docDefaults`, Word uses Calibri 12pt with 8pt after and a line of 278/240, and other viewers pick something else. `NewDocumentDefaults` writes Word's values. East Asian and complex-script text use theme fonts, because that is Word's fallback, and naming a font there moves the text to Times New Roman.
- Word fills in the character and paragraph halves separately, and only when they are missing. An `rPrDefault` without a size is 10pt, and one without a font is Times New Roman. So `Styles.SetDefaults` merges onto what is there.
- **That merge works on elements, not format objects** (`PropertiesOverlay`), because `Font` has no theme font references and would drop them. Most children replace the one with the same name. `rFonts`, `lang`, `u`, `spacing` and `ind` merge attribute by attribute, and setting an attribute removes the ones Word would use instead of it: `ascii` removes `asciiTheme`, `after` removes `afterAutospacing` and `afterLines`, and `firstLine` removes `hanging`.
- **The settings part has `compatibilityMode` 15**, or Word opens the document in Word 2007 mode. Add anything else to the settings with `SchemaOrder.Place`.
- `OpenForAppend` writes none of this, because a template's own settings should apply.
- **Relationship ids are fixed** (`rStyles`, `rNumbering`, `rImage{n}`) or counted by the package (`R{n}`, for links, headers and footers), so the same calls give the same file, byte for byte. `DeterminismTests` pins it.
- **Fixed ids still have to be free.** `rImage{n}` skips the ids that the part already uses, and drawing ids continue after the largest one in the document. Otherwise a picture added to an opened document replaces one that was there. `ImageIdTests` pins both.


## Things that go wrong without an error

- **A relationship belongs to the part that the content is in.** A picture or link in a header needs its relationship on the header part. `AddImage` and `AddLink` use `PartRelationships.OwnerOf`. Content built on its own has no part yet, so it registers with the main part, and `PartRelationships.MoveInto` moves the relationship when the content is appended. Every method that appends content has to call it.
- **`MoveInto` takes an id that the part already has for the right one**, so the id of a link has to be free in every part. The package counts on from the ids it has read, so `AddLinkRelationship` reads those of all parts before the first link.
- **`OpenXmlPackage.Clone` doesn't copy the core properties**, such as the title and author. `Document.CopyTo` does it by hand.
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


## Parsing text

Methods that parse text take a `ReadOnlySpan<char>`, and have an overload for `string`, because callers often have a slice of something longer. .NET Framework has no spans without another package, so only the `string` overload exists there. In those files, the `Characters` alias is whichever type the framework has.
