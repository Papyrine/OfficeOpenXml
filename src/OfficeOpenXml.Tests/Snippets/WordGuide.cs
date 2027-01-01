#region WordUsings

using OfficeOpenXml.Wordprocessing;
using A = OfficeOpenXml.Drawing;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using PIC = OfficeOpenXml.Drawing.Pictures;

#endregion

namespace Snippets;

/// <summary>
/// The code in docs/HowToWord.md. MarkdownSnippets copies each region into it when this project builds.
/// It is based on Microsoft's samples, from https://github.com/OfficeDev/open-xml-docs under the MIT license.
/// </summary>
public class WordGuide
{
    #region WordFormatRun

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

    #endregion

    [Test]
    public async Task Format()
    {
        using var document = Create(new Paragraph(new Run(new Text("Text"))));
        var run = document.MainDocumentPart!.Document!.Descendants<Run>().Single();

        FormatRun(run);

        await Assert.That(run.FirstChild).IsTypeOf<RunProperties>();
        await GuideAssert.IsValid(document);
    }

    #region WordAddStyle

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

    #endregion

    #region WordApplyStyle

    static void ApplyStyle(Paragraph paragraph, string styleId)
    {
        paragraph.ParagraphProperties ??= new();
        paragraph.ParagraphProperties.ParagraphStyleId = new()
        {
            Val = styleId
        };
    }

    #endregion

    [Test]
    public async Task Styles()
    {
        using var document = Create(new Paragraph(new Run(new Text("Text"))));
        var mainPart = document.MainDocumentPart!;
        var paragraph = mainPart.Document!.Descendants<Paragraph>().Single();

        AddWarningStyle(mainPart);
        ApplyStyle(paragraph, "Warning");

        await Assert.That(paragraph.FirstChild).IsTypeOf<ParagraphProperties>();
        await GuideAssert.IsValid(document);
    }

    #region WordReplaceStyles

    static void CopyStyles(MainDocumentPart source, MainDocumentPart target)
    {
        var part = target.StyleDefinitionsPart ?? target.AddNewPart<StyleDefinitionsPart>();
        using var styles = source.StyleDefinitionsPart!.GetStream(FileMode.Open, FileAccess.Read);
        part.FeedData(styles);
    }

    #endregion

    [Test]
    public async Task ReplaceStyles()
    {
        using var source = Create(new Paragraph());
        AddWarningStyle(source.MainDocumentPart!);
        source.Save();
        using var target = Create(new Paragraph());

        CopyStyles(source.MainDocumentPart!, target.MainDocumentPart!);

        await Assert.That(target.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Elements<Style>().Single().StyleId!.Value).IsEqualTo("Warning");
        await GuideAssert.IsValid(target);
    }

    #region WordAddTable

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

    #endregion

    #region WordChangeCell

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

    #endregion

    [Test]
    public async Task Tables()
    {
        var table = CreateTable([["State", "Code"], ["Hawaii", "HI"], ["Massachusetts", "MA"]]);
        using var document = Create(table, new Paragraph());

        SetCellText(table, 1, 1, "96");

        var cells = table.Descendants<TableCell>().Select(_ => _.InnerText);
        await Assert.That(cells).IsEquivalentTo(["State", "Code", "Hawaii", "96", "Massachusetts", "MA"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region WordAddPicture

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

    #endregion

    [Test]
    public async Task Pictures()
    {
        var paragraph = new Paragraph();
        using var document = Create(paragraph);
        var mainPart = document.MainDocumentPart!;

        for (var i = 0; i < 2; i++)
        {
            using var png = GetStream(TestFiles.Image);
            paragraph.AppendChild(CreatePicture(mainPart, png, "A logo", 64, 32));
        }

        var ids = paragraph.Descendants<DW.DocProperties>().Select(_ => _.Id!.Value);
        await Assert.That(ids).IsEquivalentTo([1u, 2u], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region WordAddComment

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

    #endregion

    static void ReadComments(MainDocumentPart mainPart)
    {
        #region WordReadComments

        foreach (var comment in mainPart.WordprocessingCommentsPart?.Comments?.Elements<Comment>() ?? [])
        {
            Console.WriteLine($"{comment.Author}: {comment.InnerText}");
        }

        #endregion
    }

    #region WordDeleteComments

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

    #endregion

    [Test]
    public async Task Comments()
    {
        var styled = new Paragraph(new Run(new Text("First")));
        ApplyStyle(styled, "Warning");
        using var document = Create(styled, new Paragraph(new Run(new Text("Second"))));
        var mainPart = document.MainDocumentPart!;
        AddWarningStyle(mainPart);
        foreach (var paragraph in mainPart.Document!.Body!.Elements<Paragraph>())
        {
            AddComment(mainPart, paragraph, "Jose", "Is this right?");
            AddComment(mainPart, paragraph, "Maria", "Yes");
        }

        await GuideAssert.IsValid(document);

        DeleteComments(mainPart, "Jose");
        ReadComments(mainPart);

        var output = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(output).IsEquivalentTo(["Maria: Yes", "Maria: Yes"], CollectionOrdering.Matching);
        await Assert.That(mainPart.Document.Descendants<CommentRangeStart>().Select(_ => _.Id!.Value!)).IsEquivalentTo(["1", "3"], CollectionOrdering.Matching);
        await Assert.That(mainPart.Document.Descendants<CommentReference>()).Count().IsEqualTo(2);
        await GuideAssert.IsValid(document);
    }

    #region WordReplaceHeader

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

    #endregion

    #region WordRemoveHeaders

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

    #endregion

    [Test]
    public async Task Headers()
    {
        using var document = CreateWithTwoSections();
        var mainPart = document.MainDocumentPart!;

        ReplaceHeader(mainPart, "Old");
        ReplaceHeader(mainPart, "New");

        await Assert.That(mainPart.HeaderParts.Single().Header!.InnerText).IsEqualTo("New");
        await Assert.That(mainPart.Document!.Descendants<HeaderReference>()).Count().IsEqualTo(2);
        await GuideAssert.IsValid(document);

        RemoveHeadersAndFooters(mainPart);

        await Assert.That(mainPart.HeaderParts).IsEmpty();
        await Assert.That(mainPart.Document.Descendants<HeaderReference>()).IsEmpty();
        await GuideAssert.IsValid(document);
    }

    #region WordLandscape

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

    #endregion

    [Test]
    public async Task Landscape()
    {
        using var document = CreateWithTwoSections();
        var mainPart = document.MainDocumentPart!;

        SetLandscape(mainPart);
        SetLandscape(mainPart);

        var sizes = mainPart.Document!.Descendants<PageSize>().Select(_ => $"{_.Width}x{_.Height} {_.Orient!.InnerText}");
        await Assert.That(sizes).IsEquivalentTo(["16838x11906 landscape", "16838x11906 landscape"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region WordReplaceText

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

    #endregion

    #region WordReplaceTextWithReader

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

    #endregion

    [Test]
    public async Task Replace()
    {
        using var document = Create(new Paragraph(new Run(new Text("Dear NAME,"))), new Paragraph(new Run(new TabChar(), new Text("Bye NAME"))));
        var mainPart = document.MainDocumentPart!;

        ReplaceText(mainPart, "NAME", "Maria");
        await Assert.That(mainPart.Document!.InnerText).IsEqualTo("Dear Maria,Bye Maria");

        document.Save();
        ReplaceTextWithReader(mainPart, "Maria", "Jose");
        await Assert.That(mainPart.Document!.InnerText).IsEqualTo("Dear Jose,Bye Jose");
        await Assert.That(mainPart.Document.Descendants<TabChar>()).Count().IsEqualTo(1);
        await GuideAssert.IsValid(document);
    }

    #region WordRemoveHiddenText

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

    #endregion

    [Test]
    public async Task HiddenText()
    {
        using var document = Create(
            new Paragraph(
                new Run(new Text("Visible")),
                new Run(new RunProperties(new Vanish()), new Text("Hidden")),
                new Run(
                    new RunProperties(
                        new Vanish
                        {
                            Val = false
                        }),
                    new Text("Shown"))));

        RemoveHiddenText(document.MainDocumentPart!);

        await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo("VisibleShown");
        await GuideAssert.IsValid(document);
    }

    #region WordAcceptRevisions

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

    #endregion

    [Test]
    public async Task Revisions()
    {
        const string by = "w:id='1' w:author='Jose' w:date='2027-01-31T00:00:00Z'";
        using var document = Create();
        var mainPart = document.MainDocumentPart!;
        mainPart.Document!.Body = new(
            $"""
             <w:body xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>
               <w:p>
                 <w:r><w:rPr><w:b/><w:rPrChange {by}><w:rPr/></w:rPrChange></w:rPr><w:t>Kept</w:t></w:r>
                 <w:del {by}><w:r><w:delText>Deleted</w:delText></w:r></w:del>
                 <w:ins {by}><w:r><w:t>Inserted1</w:t></w:r><w:r><w:t>Inserted2</w:t></w:r></w:ins>
               </w:p>
               <w:p>
                 <w:pPr><w:rPr><w:del {by}/></w:rPr></w:pPr>
                 <w:r><w:t>Joined1</w:t></w:r>
               </w:p>
               <w:p>
                 <w:pPr><w:rPr><w:del {by}/></w:rPr></w:pPr>
                 <w:r><w:t>Joined2</w:t></w:r>
               </w:p>
               <w:p>
                 <w:pPr><w:jc w:val='center'/></w:pPr>
                 <w:r><w:t>Joined3</w:t></w:r>
               </w:p>
               <w:moveFromRangeStart {by} w:name='move1'/>
               <w:p><w:moveFrom {by}><w:r><w:t>Moved</w:t></w:r></w:moveFrom></w:p>
               <w:moveFromRangeEnd w:id='1'/>
               <w:tbl>
                 <w:tblPr/>
                 <w:tblGrid><w:gridCol/></w:tblGrid>
                 <w:tr><w:trPr><w:del {by}/></w:trPr><w:tc><w:p><w:r><w:t>DeletedRow</w:t></w:r></w:p></w:tc></w:tr>
                 <w:tr><w:trPr><w:ins {by}/></w:trPr><w:tc><w:p><w:r><w:t>InsertedRow</w:t></w:r></w:p></w:tc></w:tr>
               </w:tbl>
               <w:p><w:moveTo {by}><w:r><w:t>Moved</w:t></w:r></w:moveTo></w:p>
             </w:body>
             """);

        AcceptRevisions(mainPart);

        var paragraphs = mainPart.Document.Descendants<Paragraph>().Select(_ => _.InnerText);
        await Assert.That(paragraphs).IsEquivalentTo(
            ["KeptInserted1Inserted2", "Joined1Joined2Joined3", "", "InsertedRow", "Moved"],
            CollectionOrdering.Matching);
        await Assert.That(mainPart.Document.OuterXml).DoesNotContain("Jose");
        await GuideAssert.IsValid(document);
    }

    #region WordRemoveMacros

    static void RemoveMacros(string docmPath, string docxPath)
    {
        File.Copy(docmPath, docxPath, overwrite: true);

        // This also deletes the macros, because the new type can't have any
        using var document = WordprocessingDocument.Open(docxPath, isEditable: true);
        document.ChangeDocumentType(WordprocessingDocumentType.Document);
    }

    #endregion

    [Test]
    public async Task Macros()
    {
        using var docm = new TempFile(".docm");
        using var docx = new TempFile(".docx");
        using (var document = WordprocessingDocument.Create(docm, WordprocessingDocumentType.MacroEnabledDocument))
        {
            var mainPart = document.AddMainDocumentPart();
            mainPart.Document = new(new Body(new Paragraph(new Run(new Text("Text")))));
            using var macros = new MemoryStream([1, 2, 3]);
            mainPart.AddNewPart<VbaProjectPart>().FeedData(macros);
        }

        RemoveMacros(docm, docx);

        using var result = WordprocessingDocument.Open(docx, isEditable: false);
        await Assert.That(result.DocumentType).IsEqualTo(WordprocessingDocumentType.Document);
        await Assert.That(result.MainDocumentPart!.VbaProjectPart).IsNull();
        await Assert.That(result.MainDocumentPart.Document!.InnerText).IsEqualTo("Text");
        await GuideAssert.IsValid(result);
    }

    static WordprocessingDocument Create(params OpenXmlElement[] content)
    {
        var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        document.AddMainDocumentPart().Document = new(new Body(content));
        return document;
    }

    static WordprocessingDocument CreateWithTwoSections()
    {
        return Create(
            new Paragraph(new ParagraphProperties(Portrait())),
            new Paragraph(),
            Portrait());

        static SectionProperties Portrait() =>
            new(
                new PageSize
                {
                    Width = 11906,
                    Height = 16838
                });
    }
}
