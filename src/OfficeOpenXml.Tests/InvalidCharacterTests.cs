using OfficeOpenXml.Spreadsheet;
#if NET
using OfficeOpenXml.Streaming;
#endif
using A = OfficeOpenXml.Drawing;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// XML can't have some characters, and writing them threw an ArgumentException. They are written the way Excel does in its own
/// elements, and removed in any other.
/// </summary>
/// <remarks>
/// https://github.com/dotnet/Open-XML-SDK/issues/1532
/// </remarks>
public class InvalidCharacterTests
{
    // One of each kind: a control character, half of a pair, one that isn't a character, a whole pair and the allowed controls
    const string text = "a\u0002b\uD83Dc\uFFFFd\uD83D\uDE00\te";
    const string removed = "abcd\uD83D\uDE00\te";
    const string escaped = "a_x0002_b_xD83D_c_xFFFF_d\uD83D\uDE00\te";

    [Test]
    public async Task AreRemovedFromTextAndAttributesOfWord()
    {
        var run = new W.Run(new W.RunProperties(new W.RunFonts {Ascii = text}), new W.Text(text));

        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new(new W.Body(new W.Paragraph(run)));
        }

        using var reopened = WordprocessingDocument.Open(stream, false);
        var body = reopened.MainDocumentPart!.Document!.Body!;

        await Assert.That(body.InnerText).IsEqualTo(removed);
        await Assert.That(body.Descendants<W.RunFonts>().Single().Ascii!.Value).IsEqualTo(removed);

        // What was set isn't changed
        await Assert.That(run.InnerText).IsEqualTo(text);
        await Assert.That(run.GetFirstChild<W.RunProperties>()!.RunFonts!.Ascii!.Value).IsEqualTo(text);
        await Assert.That(run.OuterXml).Contains(removed);
        await Assert.That(run.InnerXml).Contains(removed);
    }

    [Test]
    public async Task AreEscapedInTextAndAttributesOfExcel()
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.AddNewPart<WorksheetPart>("sheet").Worksheet = new(
                new SheetData(
                    new Row(
                        new Cell(new InlineString(new Text(text)))
                        {
                            DataType = CellValues.InlineString
                        },
                        new Cell(new CellFormula($"\"{text}\""), new CellValue(text))
                        {
                            DataType = CellValues.String
                        })),
                new HeaderFooter(new OddHeader(text)));
            workbookPart.AddNewPart<SharedStringTablePart>("strings").SharedStringTable = new(new SharedStringItem(new Text(text)));
            workbookPart.Workbook = new(
                new Sheets(
                    new Sheet
                    {
                        Name = text,
                        SheetId = 1,
                        Id = "sheet"
                    }));
        }

        using var reopened = SpreadsheetDocument.Open(stream, false);
        var reopenedPart = reopened.WorkbookPart!;
        var worksheet = reopenedPart.WorksheetParts.Single().Worksheet!;

        await Assert.That(reopenedPart.Workbook!.Sheets!.GetFirstChild<Sheet>()!.Name!.Value).IsEqualTo(escaped);
        await Assert.That(reopenedPart.SharedStringTablePart!.SharedStringTable!.InnerText).IsEqualTo(escaped);
        await Assert.That(worksheet.Descendants<InlineString>().Single().InnerText).IsEqualTo(escaped);
        await Assert.That(worksheet.Descendants<CellFormula>().Single().Text).IsEqualTo($"\"{escaped}\"");
        await Assert.That(worksheet.Descendants<CellValue>().Single().Text).IsEqualTo(escaped);
        await Assert.That(worksheet.Descendants<OddHeader>().Single().Text).IsEqualTo(escaped);
        await Assert.That(new OpenXmlValidator().Validate(reopened)).IsEmpty();
    }

    /// <summary>
    /// The header of a table has to match the name of its column, so both are written the same way.
    /// </summary>
    [Test]
    public async Task HeaderOfATableMatchesItsColumn()
    {
        var column = new TableColumn
        {
            Id = 1,
            Name = text
        };
        var cell = new CellValue(text);

        await Assert.That(column.GetAttribute("name", "").Value).IsEqualTo(text);
        await Assert.That(column.OuterXml).Contains($"name=\"{escaped.Replace("\t", "&#x9;")}\"");
        await Assert.That(cell.OuterXml).Contains($">{escaped}<");
    }

    /// <summary>
    /// Excel leaves them out there too, and so do Word and PowerPoint.
    /// </summary>
    [Test]
    public async Task AreRemovedFromShapesInExcel()
    {
        await Assert.That(new A.Text(text).OuterXml).Contains($">{removed}<");
        await Assert.That(new OfficeOpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties
        {
            Id = 1,
            Name = "a\u0002b"
        }.OuterXml).Contains("name=\"ab\"");
    }

    /// <summary>
    /// The elements that Microsoft added are in a namespace of their own.
    /// </summary>
    [Test]
    public async Task AreEscapedInLaterElementsOfExcel() =>
        await Assert.That(new OfficeOpenXml.Office2019.Excel.ThreadedComments.ThreadedCommentText("a\u0002b").OuterXml).Contains(">a_x0002_b<");

    /// <summary>
    /// Excel cuts off the text of a cell there, and doesn't open a file that has it in a formula.
    /// </summary>
    [Test]
    public async Task NullCharacterIsAlwaysRemoved()
    {
        await Assert.That(new CellValue("a\0b").OuterXml).Contains(">ab<");
        await Assert.That(new W.Text("a\0b").OuterXml).Contains(">ab<");
    }

    /// <summary>
    /// Excel reads this as the letter A. Whoever wants it as text has to escape it, as before.
    /// </summary>
    [Test]
    public async Task WhatLooksEscapedIsLeftAlone() =>
        await Assert.That(new CellValue("_x0041_").OuterXml).Contains(">_x0041_<");

    [Test]
    [Arguments("a\tb\nc", "a\tb\nc")]
    [Arguments("\uD83D\uDE00", "\uD83D\uDE00")]
    [Arguments("\uFFFD\uE000", "\uFFFD\uE000")]
    [Arguments("\u007F\u0085", "\u007F\u0085")]
    [Arguments("", "")]
    [Arguments("\u0001", "_x0001_")]
    [Arguments("\u001F\uFFFE", "_x001F__xFFFE_")]
    [Arguments("\uDE00\uD83D", "_xDE00__xD83D_")]
    [Arguments("\uD83D\uD83D\uDE00", "_xD83D_\uD83D\uDE00")]
    public async Task OnlyWhatXmlDoesNotAllowIsEscaped(string value, string expected) =>
        await Assert.That(XmlText.Get(value, new CellValue())).IsEqualTo(expected);

    [Test]
    public async Task CleanTextIsNotCopied()
    {
        const string clean = "Two lines\nand an emoji \uD83D\uDE00";

        await Assert.That(XmlText.Get(clean, new CellValue())).IsSameReferenceAs(clean);
        await Assert.That(XmlText.Get(clean, new W.Text())).IsSameReferenceAs(clean);
        await Assert.That(XmlText.Get(null, new W.Text())).IsNull();
    }

    [Test]
    public async Task AttributesThatAreNotInTheSchemaAreCovered()
    {
        var paragraph = new W.Paragraph();
        paragraph.SetAttribute(new("q", "name", "urn:q", "a\u0002b"));

        await Assert.That(paragraph.OuterXml).Contains("name=\"ab\"");

        var unknown = new OpenXmlUnknownElement("q", "element", "urn:q");
        unknown.SetAttribute(new("name", "", "a\u0002b"));

        await Assert.That(unknown.OuterXml).Contains("name=\"ab\"");
    }

    [Test]
    public async Task WriterCoversTextAndAttributes()
    {
        var xml = Write(writer =>
        {
            writer.WriteStartElement(new Row());
            writer.WriteStartElement(new Cell(), [new("t", "", "str"), new("x", "", "a\u0002b")]);
            writer.WriteStartElement(new CellValue());
            writer.WriteString("a\u0002b");
            writer.WriteString("c");
            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteElement(new Cell(new CellFormula("d\u0002e")));
            writer.WriteStartElement(new Cell
            {
                CellReference = "f\u0002g"
            });
            writer.WriteEndElement();
            writer.WriteEndElement();
        });

        await Assert.That(xml).Contains("x=\"a_x0002_b\"");
        await Assert.That(xml).Contains(">a_x0002_bc<");
        await Assert.That(xml).Contains(">d_x0002_e<");
        await Assert.That(xml).Contains("r=\"f_x0002_g\"");

        var word = Write(writer =>
        {
            writer.WriteStartElement(new W.Text(), [new("x", "", "a\u0002b")]);
            writer.WriteString("a\u0002b");
            writer.WriteEndElement();
        });

        await Assert.That(word).Contains("x=\"ab\"");
        await Assert.That(word).Contains(">ab<");

        static string Write(Action<OpenXmlWriter> write)
        {
            using var stream = new MemoryStream();
            using (var writer = OpenXmlWriter.Create(stream))
            {
                write(writer);
            }

            return Encoding.UTF8.GetString(stream.ToArray());
        }
    }

    /// <summary>
    /// The reader gives the elements that are copied, which don't have to be in an object.
    /// </summary>
    [Test]
    public async Task WriterCoversWhatIsCopiedFromAReader()
    {
        using var source = new OpenXmlDomReader(new CellValue("x"));
        source.Read();

        using var stream = new MemoryStream();
        using (var writer = OpenXmlWriter.Create(stream))
        {
            writer.WriteStartElement(source, [new("x", "", "a\u0002b")]);
            writer.WriteString("a\u0002b");
            writer.WriteEndElement();
        }

        var xml = Encoding.UTF8.GetString(stream.ToArray());

        await Assert.That(xml).Contains("x=\"a_x0002_b\"");
        await Assert.That(xml).Contains(">a_x0002_b<");
    }

#if NET
    [Test]
    public async Task AsyncWriterCoversTextAndAttributes()
    {
        using var stream = new MemoryStream();
        var settings = new OpenXmlPartWriterSettings
        {
            Async = true
        };
        var writer = new OpenXmlPartWriter(stream, settings);
        await writer.WriteStartElementAsync(new Cell
        {
            CellReference = "f\u0002g"
        });
        await writer.WriteStartElementAsync(new CellValue(), [new("x", "", "a\u0002b")]);
        await writer.WriteStringAsync("a\u0002b");
        await writer.WriteEndElementAsync();
        await writer.WriteEndElementAsync();
        writer.Dispose();

        var xml = Encoding.UTF8.GetString(stream.ToArray());

        await Assert.That(xml).Contains("r=\"f_x0002_g\"");
        await Assert.That(xml).Contains("x=\"a_x0002_b\"");
        await Assert.That(xml).Contains(">a_x0002_b<");
    }
#endif

    [Test]
    public async Task PropertiesOfThePackageAreCleaned()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new(new W.Body());

            var properties = document.PackageProperties;
            properties.Title = text;
            properties.Subject = text;
            properties.Creator = text;
            properties.Keywords = text;
            properties.Description = text;
            properties.LastModifiedBy = text;
            properties.Category = text;
            properties.Identifier = text;
            properties.ContentStatus = text;
            properties.Language = "en\u0002";
            properties.Revision = "1\u0002";
            properties.Version = "2\u0002";
        }

        using var reopened = WordprocessingDocument.Open(stream, false);
        var saved = reopened.PackageProperties;

        await Assert.That(new string?[] {saved.Title, saved.Subject, saved.Creator, saved.Keywords, saved.Description, saved.LastModifiedBy, saved.Category, saved.Identifier, saved.ContentStatus}.Distinct())
            .IsEquivalentTo(new string?[] {removed});
        await Assert.That($"{saved.Language} {saved.Revision} {saved.Version}").IsEqualTo("en 1 2");
    }

    [Test]
    [Arguments("https://example.com/a\u0002b", UriKind.Absolute, "https://example.com/a%02b")]
    [Arguments("folder/a\u0002b.docx", UriKind.Relative, "folder/a%02b.docx")]
    [Arguments("folder/a\uFFFFb.docx", UriKind.Relative, "folder/a%EF%BF%BFb.docx")]
    public async Task TargetsOfLinksUseTheCodeOfTheCharacter(string target, UriKind kind, string expected)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var part = document.AddMainDocumentPart();
            part.Document = new(new W.Body());
            part.AddHyperlinkRelationship(new(target, kind), true, "link");
        }

        using var reopened = WordprocessingDocument.Open(stream, false);

        await Assert.That(reopened.MainDocumentPart!.HyperlinkRelationships.Single().Uri.OriginalString).IsEqualTo(expected);
    }

#if NET
    [Test]
    public async Task StreamedRowsAreCovered()
    {
        using var stream = new MemoryStream();
        using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            var cell = new Cell(new InlineString(new Text("a\u0002b")))
            {
                DataType = CellValues.InlineString
            };
            workbook.AddWorksheet("One", new(new SheetData()), [new Row(cell)]);
        }

        using var reopened = SpreadsheetDocument.Open(stream, false);

        await Assert.That(reopened.WorkbookPart!.WorksheetParts.Single().Worksheet!.InnerText).IsEqualTo("a_x0002_b");
    }
#endif
}
