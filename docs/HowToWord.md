# How to change Word documents

Examples for changing what is already in a Word document, with the element classes in `OfficeOpenXml.Wordprocessing`.

To create a document, add to the end of one, or read its text and formatting, [`OfficeOpenXml.Word`](Word.md) takes less code. It can't change existing content.

This guide is based on [Microsoft's documentation](https://learn.microsoft.com/en-us/office/open-xml/word/overview) of the Open XML SDK, from [OfficeDev/open-xml-docs](https://github.com/OfficeDev/open-xml-docs). The text is new, and the code is adapted to this library and tested with it.

* [How a document is structured](#how-a-document-is-structured)
* Text: [replace](#replace-text), [format](#format-text), [styles](#add-and-apply-a-style), [hidden text](#remove-hidden-text)
* Content: [tables](#add-a-table), [pictures](#add-a-picture), [comments](#add-a-comment)
* Pages: [headers](#replace-the-header), [landscape](#change-the-pages-to-landscape)
* [Accept all tracked changes](#accept-all-tracked-changes)
* [Change a .docm to a .docx](#change-a-docm-to-a-docx)

For opening and saving, and for properties such as the title, see [Opening files and working with parts](HowToPackages.md).

The code uses `OfficeOpenXml`, `OfficeOpenXml.Packaging` and these. The ones with a short name are only for pictures:

<!-- snippet: WordUsings -->
<a id='snippet-WordUsings'></a>
```cs
using OfficeOpenXml.Wordprocessing;
using A = OfficeOpenXml.Drawing;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using PIC = OfficeOpenXml.Drawing.Pictures;
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L1-L8' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordUsings' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## How a document is structured

The text is in the main part, `WordprocessingDocument.MainDocumentPart`. Its body has paragraphs and tables. The text of a paragraph is divided into runs, and a run is text with one format:

```xml
<w:body>
  <w:p>                                     <!-- Paragraph -->
    <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>  <!-- ParagraphProperties -->
    <w:r>                                   <!-- Run -->
      <w:rPr><w:b/></w:rPr>                 <!-- RunProperties -->
      <w:t>Some text</w:t>                  <!-- Text -->
    </w:r>
  </w:p>
  <w:sectPr/>                               <!-- SectionProperties: page size, margins, headers -->
</w:body>
```

The rest is in other parts, which the main part leads to:

| Part | What it has |
|---|---|
| `StyleDefinitionsPart` | Styles |
| `NumberingDefinitionsPart` | The formats of lists |
| `HeaderParts`, `FooterParts` | One part for each header and footer |
| `FootnotesPart`, `EndnotesPart` | Notes |
| `WordprocessingCommentsPart` | Comments |
| `ImageParts` | Pictures |

The order of elements matters. Set properties such as `run.RunProperties`, which put the element in its place, and don't append them. `AddChild` does the same for elements that have no property.

Spaces at the start or end of a `Text` are only kept with `Space = SpaceProcessingModeValues.Preserve`.


## Replace text

<!-- snippet: WordReplaceText -->
<a id='snippet-WordReplaceText'></a>
```cs
static void ReplaceText(MainDocumentPart mainPart, string oldText, string newText)
{
    foreach (var text in mainPart.Document!.Descendants<Text>())
    {
        if (text.Text.Contains(oldText))
        {
            text.Text = text.Text.Replace(oldText, newText);
        }
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L509-L522' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordReplaceText' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This doesn't find text that is divided over several runs. Word starts a new run for more than a change of format, for example where the spelling was corrected or the text was edited later. So in a template, type each placeholder in one go, or use content controls or bookmarks for them.

Headers, footers and notes are in their own parts, so they have to be searched too.

For large documents, this reads the main part and writes a new one at the same time, without having all of its elements in memory:

<!-- snippet: WordReplaceTextWithReader -->
<a id='snippet-WordReplaceTextWithReader'></a>
```cs
static void ReplaceTextWithReader(MainDocumentPart mainPart, string oldText, string newText)
{
    using var result = new MemoryStream();
    using (var reader = OpenXmlReader.Create(mainPart))
    using (var writer = OpenXmlWriter.Create(result))
    {
        writer.WriteStartDocument();
        while (reader.Read())
        {
            if (reader.IsEndElement)
            {
                writer.WriteEndElement();
                continue;
            }

            writer.WriteStartElement(reader);

            // Empty for the elements that have no text
            var text = reader.GetText();
            if (reader.ElementType == typeof(Text))
            {
                text = text.Replace(oldText, newText);
            }

            if (text.Length > 0)
            {
                writer.WriteString(text);
            }
        }
    }

    result.Position = 0;
    mainPart.FeedData(result);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L524-L561' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordReplaceTextWithReader' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Format text

<!-- snippet: WordFormatRun -->
<a id='snippet-WordFormatRun'></a>
```cs
static void FormatRun(Run run)
{
    run.RunProperties ??= new();
    run.RunProperties.RunFonts = new()
    {
        Ascii = "Arial",
        HighAnsi = "Arial"
    };
    run.RunProperties.Bold = new();
    run.RunProperties.Color = new()
    {
        Val = "C00000"
    };
    // In half points, so this is 14 points
    run.RunProperties.FontSize = new()
    {
        Val = "28"
    };
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L18-L40' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordFormatRun' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`HighAnsi` is for characters outside ASCII, such as é. Arabic and Hebrew use `ComplexScript`, and Chinese, Japanese and Korean use `EastAsia`.


## Add and apply a style

<!-- snippet: WordAddStyle -->
<a id='snippet-WordAddStyle'></a>
```cs
static void AddWarningStyle(MainDocumentPart mainPart)
{
    var part = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
    part.Styles ??= new();
    part.Styles.AppendChild(
        new Style
        {
            Type = StyleValues.Paragraph,
            CustomStyle = true,
            StyleId = "Warning",
            StyleName = new()
            {
                Val = "Warning"
            },
            BasedOn = new()
            {
                Val = "Normal"
            },
            // Shows it in the gallery of styles
            PrimaryStyle = new(),
            StyleRunProperties = new(
                new Bold(),
                new Color
                {
                    Val = "C00000"
                })
        });
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L54-L85' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordAddStyle' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Everything that a style doesn't set comes from the one in `BasedOn`. A style for a part of a paragraph has the type `StyleValues.Character`, and is applied with `RunProperties.RunStyle`.

A paragraph has the ID of its style, not the name that Word shows. They are often different: the ID of `heading 1` is `Heading1`.

<!-- snippet: WordApplyStyle -->
<a id='snippet-WordApplyStyle'></a>
```cs
static void ApplyStyle(Paragraph paragraph, string styleId)
{
    paragraph.ParagraphProperties ??= new();
    paragraph.ParagraphProperties.ParagraphStyleId = new()
    {
        Val = styleId
    };
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L87-L98' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordApplyStyle' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Word ignores the ID of a style that the document doesn't have. That includes the built-in styles, which are only in a document once something uses them. `Styles.EnsureBuiltIn` in [`OfficeOpenXml.Word`](Word.md) adds those.


## Use the styles of another document

<!-- snippet: WordReplaceStyles -->
<a id='snippet-WordReplaceStyles'></a>
```cs
static void CopyStyles(MainDocumentPart source, MainDocumentPart target)
{
    var part = target.StyleDefinitionsPart ?? target.AddNewPart<StyleDefinitionsPart>();
    using var styles = source.StyleDefinitionsPart!.GetStream(FileMode.Open, FileAccess.Read);
    part.FeedData(styles);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L114-L123' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordReplaceStyles' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Numbered styles also need the `NumberingDefinitionsPart` of the other document. Its text refers to those lists by number, so that part can only be replaced when the target document has no lists of its own.


## Remove hidden text

<!-- snippet: WordRemoveHiddenText -->
<a id='snippet-WordRemoveHiddenText'></a>
```cs
static void RemoveHiddenText(MainDocumentPart mainPart)
{
    var hidden = mainPart.Document!
        .Descendants<Run>()
        // <w:vanish w:val="false" /> shows text that a style hides
        .Where(_ => _.RunProperties?.Vanish is { } vanish && (vanish.Val?.Value ?? true))
        .ToList();
    foreach (var run in hidden)
    {
        run.Remove();
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L579-L594' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordRemoveHiddenText' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Text that is hidden by its style stays.


## Add a table

<!-- snippet: WordAddTable -->
<a id='snippet-WordAddTable'></a>
```cs
static Table CreateTable(string[][] rows)
{
    var table = new Table(
        new TableProperties(
            new TableBorders(
                new TopBorder
                {
                    Val = BorderValues.Single,
                    Size = 4
                },
                new BottomBorder
                {
                    Val = BorderValues.Single,
                    Size = 4
                },
                new InsideHorizontalBorder
                {
                    Val = BorderValues.Single,
                    Size = 4
                })),
        new TableGrid(rows[0].Select(_ => new GridColumn())));

    foreach (var row in rows)
    {
        // A cell needs at least one paragraph, even when it is empty
        table.AppendChild(new TableRow(row.Select(_ => new TableCell(new Paragraph(new Run(new Text(_)))))));
    }

    return table;
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L139-L172' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordAddTable' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Add the table to the body, or to another cell. When it is the last thing in a cell, a paragraph has to follow it.


## Change a cell

<!-- snippet: WordChangeCell -->
<a id='snippet-WordChangeCell'></a>
```cs
static void SetCellText(Table table, int row, int column, string text)
{
    var cell = table
        .Elements<TableRow>()
        .ElementAt(row)
        .Elements<TableCell>()
        .ElementAt(column);

    // Keep the first paragraph, because it has the alignment and the style
    var paragraph = cell.Elements<Paragraph>().First();
    paragraph.RemoveAllChildren<Run>();
    paragraph.AppendChild(new Run(new Text(text)));
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L174-L190' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordChangeCell' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Merged cells count as one, so the second cell of a row isn't always in the second column.


## Add a picture

<!-- snippet: WordAddPicture -->
<a id='snippet-WordAddPicture'></a>
```cs
static Run CreatePicture(MainDocumentPart mainPart, Stream png, string description, int widthInPixels, int heightInPixels)
{
    var imagePart = mainPart.AddImagePart(ImagePartType.Png);
    imagePart.FeedData(png);

    // Sizes are in EMU. There are 914,400 in an inch, so 9,525 in a pixel at 96 DPI
    var width = widthInPixels * 9525L;
    var height = heightInPixels * 9525L;

    // Every drawing in the document needs its own id
    var id = mainPart.Document!
        .Descendants<DW.DocProperties>()
        .Select(_ => _.Id!.Value)
        .DefaultIfEmpty(0u)
        .Max() + 1;

    return new(
        new Drawing(
            new DW.Inline(
                new DW.Extent
                {
                    Cx = width,
                    Cy = height
                },
                new DW.DocProperties
                {
                    Id = id,
                    Name = $"Picture {id}",
                    Description = description
                },
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties
                                {
                                    Id = id,
                                    Name = $"Picture {id}"
                                },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip
                                {
                                    Embed = mainPart.GetIdOfPart(imagePart)
                                },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset
                                    {
                                        X = 0,
                                        Y = 0
                                    },
                                    new A.Extents
                                    {
                                        Cx = width,
                                        Cy = height
                                    }),
                                new A.PresetGeometry
                                {
                                    Preset = A.ShapeTypeValues.Rectangle
                                })))
                    {
                        Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture"
                    }))));
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L205-L274' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordAddPicture' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`description` is the alternative text, for people who can't see the picture. Word doesn't read the size from the image, so wrong numbers stretch it.


## Add a comment

<!-- snippet: WordAddComment -->
<a id='snippet-WordAddComment'></a>
```cs
static void AddComment(MainDocumentPart mainPart, Paragraph paragraph, string author, string text)
{
    var part = mainPart.WordprocessingCommentsPart ?? mainPart.AddNewPart<WordprocessingCommentsPart>();
    part.Comments ??= new();

    var lastId = part.Comments
        .Elements<Comment>()
        .Select(_ => int.Parse(_.Id!.Value!, CultureInfo.InvariantCulture))
        .DefaultIfEmpty(-1)
        .Max();
    var id = (lastId + 1).ToString(CultureInfo.InvariantCulture);

    part.Comments.AppendChild(
        new Comment(new Paragraph(new Run(new Text(text))))
        {
            Id = id,
            Author = author,
            Date = DateTime.UtcNow
        });

    // The text between the start and the end is what the comment is about
    paragraph.InsertAfter(
        new CommentRangeStart
        {
            Id = id
        },
        paragraph.ParagraphProperties);
    paragraph.Append(
        new CommentRangeEnd
        {
            Id = id
        },
        new Run(
            new CommentReference
            {
                Id = id
            }));
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L294-L335' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordAddComment' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The comment is about the whole paragraph here. For a part of it, put the start and the end around those runs.


## Read comments

<!-- snippet: WordReadComments -->
<a id='snippet-WordReadComments'></a>
```cs
foreach (var comment in mainPart.WordprocessingCommentsPart?.Comments?.Elements<Comment>() ?? [])
{
    Console.WriteLine($"{comment.Author}: {comment.InnerText}");
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L339-L346' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordReadComments' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Delete the comments of one author

<!-- snippet: WordDeleteComments -->
<a id='snippet-WordDeleteComments'></a>
```cs
static void DeleteComments(MainDocumentPart mainPart, string author)
{
    var comments = mainPart.WordprocessingCommentsPart?.Comments?
        .Elements<Comment>()
        .Where(_ => _.Author?.Value == author)
        .ToList() ?? [];
    var ids = comments.Select(_ => _.Id?.Value).ToList();

    // The comments, and the three places in the text that refer to each of them
    var document = mainPart.Document!;
    List<OpenXmlElement> elements =
    [
        .. comments,
        .. document.Descendants<CommentRangeStart>().Where(_ => ids.Contains(_.Id?.Value)),
        .. document.Descendants<CommentRangeEnd>().Where(_ => ids.Contains(_.Id?.Value)),
        .. document.Descendants<CommentReference>().Where(_ => ids.Contains(_.Id?.Value))
    ];
    foreach (var element in elements)
    {
        element.Remove();
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L349-L374' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordDeleteComments' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Newer versions of Word keep replies, and whether a comment is resolved, in parts of their own, such as `WordprocessingCommentsExPart`. This leaves the entries there.


## Replace the header

<!-- snippet: WordReplaceHeader -->
<a id='snippet-WordReplaceHeader'></a>
```cs
static void ReplaceHeader(MainDocumentPart mainPart, string text)
{
    mainPart.DeleteParts(mainPart.HeaderParts.ToList());

    var part = mainPart.AddNewPart<HeaderPart>();
    part.Header = new(new Paragraph(new Run(new Text(text))));
    var id = mainPart.GetIdOfPart(part);

    // All of the sections can use the same header
    foreach (var section in Sections(mainPart))
    {
        section.RemoveAllChildren<HeaderReference>();
        section.PrependChild(
            new HeaderReference
            {
                Type = HeaderFooterValues.Default,
                Id = id
            });
    }
}

static IEnumerable<SectionProperties> Sections(MainDocumentPart mainPart)
{
    var body = mainPart.Document!.Body!;

    // The last section is in the body, and the others are in the last paragraph of each
    if (body.GetFirstChild<SectionProperties>() is null)
    {
        body.AppendChild(new SectionProperties());
    }

    return body.Descendants<SectionProperties>();
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L402-L438' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordReplaceHeader' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A section can have three headers: for the first page, for even pages and for the rest. This replaces them with one for the rest. Pages that can have their own, such as the first page of a section with a `TitlePage`, have none then.


## Remove headers and footers

<!-- snippet: WordRemoveHeaders -->
<a id='snippet-WordRemoveHeaders'></a>
```cs
static void RemoveHeadersAndFooters(MainDocumentPart mainPart)
{
    foreach (var section in mainPart.Document!.Descendants<SectionProperties>())
    {
        section.RemoveAllChildren<HeaderReference>();
        section.RemoveAllChildren<FooterReference>();
    }

    mainPart.DeleteParts(mainPart.HeaderParts.ToList());
    mainPart.DeleteParts(mainPart.FooterParts.ToList());
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L440-L454' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordRemoveHeaders' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Change the pages to landscape

<!-- snippet: WordLandscape -->
<a id='snippet-WordLandscape'></a>
```cs
static void SetLandscape(MainDocumentPart mainPart)
{
    foreach (var size in mainPart.Document!.Descendants<PageSize>())
    {
        if (size.Orient?.Value == PageOrientationValues.Landscape)
        {
            continue;
        }

        // Word uses the width and height as they are, so changing only the orientation isn't enough
        size.Orient = PageOrientationValues.Landscape;
        (size.Width, size.Height) = (size.Height, size.Width);
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L476-L493' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordLandscape' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The margins stay as they are, so what was at the top of the page is now at the side. A section without a `PageSize` is left alone.


## Accept all tracked changes

<!-- snippet: WordAcceptRevisions -->
<a id='snippet-WordAcceptRevisions'></a>
```cs
static void AcceptRevisions(MainDocumentPart mainPart)
{
    var body = mainPart.Document!.Body!;

    // Rows and text that were deleted, or moved somewhere else
    RemoveAll(body.Descendants<TableRow>().Where(_ => _.TableRowProperties?.GetFirstChild<Deleted>() is not null));
    RemoveAll(body.Descendants<DeletedRun>());
    RemoveAll(body.Descendants<MoveFromRun>());

    // Text that was inserted, or moved here. The runs stay, without the element around them
    List<OpenXmlElement> insertions = [.. body.Descendants<InsertedRun>(), .. body.Descendants<MoveToRun>()];
    foreach (var insertion in insertions)
    {
        foreach (var child in insertion.ChildElements.ToList())
        {
            child.Remove();
            insertion.InsertBeforeSelf(child);
        }

        insertion.Remove();
    }

    // Where the end of a paragraph was deleted, its text continues in the next one
    var joined = body
        .Descendants<Paragraph>()
        .Where(_ => _.ParagraphProperties?.ParagraphMarkRunProperties is { Deleted: not null } or { MoveFrom: not null })
        .ToList();
    foreach (var paragraph in joined)
    {
        if (paragraph.NextSibling() is not Paragraph next)
        {
            continue;
        }

        OpenXmlElement? previous = next.ParagraphProperties;
        foreach (var child in paragraph.ChildElements.Where(_ => _ is not ParagraphProperties).ToList())
        {
            child.Remove();
            previous = next.InsertAfter(child, previous);
        }

        paragraph.Remove();
    }

    // The marks on paragraphs and rows, and the formatting from before a change
    RemoveAll(
        body.Descendants().Where(
            _ => _ is Inserted or Deleted or MoveFrom or MoveTo or
                MoveFromRangeStart or MoveFromRangeEnd or MoveToRangeStart or MoveToRangeEnd or
                RunPropertiesChange or ParagraphMarkRunPropertiesChange or ParagraphPropertiesChange or SectionPropertiesChange or
                TablePropertiesChange or TableGridChange or TableRowPropertiesChange or TableCellPropertiesChange or TablePropertyExceptionsChange));
}

static void RemoveAll(IEnumerable<OpenXmlElement> elements)
{
    // The list is needed because removing an element while going through them would end the loop
    foreach (var element in elements.ToList())
    {
        element.Remove();
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L617-L681' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordAcceptRevisions' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

This is for text, paragraphs, rows and formatting in the body. Not handled are headers, footers and notes, inserted or merged cells, equations, and content controls that were added or deleted with track changes on.


## Change a .docm to a .docx

<!-- snippet: WordRemoveMacros -->
<a id='snippet-WordRemoveMacros'></a>
```cs
static void RemoveMacros(string docmPath, string docxPath)
{
    File.Copy(docmPath, docxPath, overwrite: true);

    // This also deletes the macros, because the new type can't have any
    using var document = WordprocessingDocument.Open(docxPath, isEditable: true);
    document.ChangeDocumentType(WordprocessingDocumentType.Document);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/WordGuide.cs#L732-L743' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordRemoveMacros' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->
