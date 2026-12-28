using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Wordprocessing;
using static OfficeOpenXml.Tests.TestAssets;
using Bold = OfficeOpenXml.Wordprocessing.Bold;
using FontSize = OfficeOpenXml.Wordprocessing.FontSize;
using Italic = OfficeOpenXml.Wordprocessing.Italic;
using Paragraph = OfficeOpenXml.Wordprocessing.Paragraph;
using Run = OfficeOpenXml.Wordprocessing.Run;
using Text = OfficeOpenXml.Wordprocessing.Text;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Saving only rewrites the parts that were changed. A change that isn't noticed would be lost, so these cover every way
/// to change an element.
/// </summary>
public class UnchangedPartTests
{
    const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    // Saving would write this differently, because of the quotes and whitespace
    const string documentXml =
        $"""
         <?xml version='1.0' encoding='UTF-8' standalone='yes'?>
         <w:document xmlns:w='{w}'
             xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
             xmlns:w14='http://schemas.microsoft.com/office/word/2010/wordml'
             xmlns:x='urn:x' xmlns:unused='urn:unused'
             mc:Ignorable='w14 x'>
           <w:body>
             <w:p w:rsidR='00A11111' x:extended='1' w14:paraId='12345678'>
               <w:pPr><w:jc w:val='left'><x:inner/></w:jc><w:ind w:left='10'/></w:pPr>
               <w:r><w:rPr><w:b w:val='0'/><w:sz w:val='20'/></w:rPr><w:t>first</w:t></w:r>
             </w:p>
             <w:p><w:r><w:t>second<w:br/></w:t></w:r></w:p>
             <x:unknown name='value'>text</x:unknown>
             <!-- comment -->
             <w:sectPr><w:pgSz w:w='100' w:h='200'/></w:sectPr>
           </w:body>
         </w:document>
         """;

    const string worksheetXml =
        """
        <?xml version='1.0' encoding='UTF-8' standalone='yes'?>
        <worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>
          <sheetData>
            <row r='1' spans='1:2 3:4'><c r='A1' s='1' t='str'><v>text</v></c></row>
          </sheetData>
        </worksheet>
        """;

    [Test]
    public async Task ReadingDoesNotRewriteParts()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document!;
            ReadEverything(root);
            await Assert.That(root.Body!.GetFirstChild<Paragraph>()!.RsidParagraphAddition!.Value).IsEqualTo("00A11111");
            await Assert.That(root.Descendants<Justification>().Single().Val!.Value).IsEqualTo(JustificationValues.Left);
            await Assert.That(root.Descendants<Bold>().Single().Val!.Value).IsFalse();
            await Assert.That(root.MCAttributes!.Ignorable!.Value).IsEqualTo("w14 x");
            _ = root.CloneNode(true);
            new OpenXmlValidator().Validate(document);
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).IsEqualTo(documentXml);
    }

    [Test]
    public async Task SaveDoesNotRewriteParts()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(
                   stream,
                   true,
                   new()
                   {
                       AutoSave = false
                   }))
        {
            ReadEverything(document.MainDocumentPart!.Document!);
            document.Save();
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).IsEqualTo(documentXml);
    }

    [Test]
    [Arguments(TestFiles.Document)]
    [Arguments(TestFiles.Spreadsheet)]
    [Arguments(TestFiles.Presentation)]
    [Arguments(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm)]
    [Arguments(TestDataStorage.V2FxTestFiles.Bvt.O12Typical)]
    [Arguments(TestDataStorage.V2FxTestFiles.Bvt.PerformanceEng)]
    public async Task ReadingFilesDoesNotRewriteParts(string name)
    {
        using var stream = new MemoryStream();
        using (var file = GetStream(name))
        {
            await file.CopyToAsync(stream);
        }

        var before = ReadParts(stream);

        using (var package = Open(stream, name))
        {
            foreach (var part in package.GetAllParts())
            {
                if (part.RootElement is { } root)
                {
                    ReadEverything(root);
                }
            }

            new OpenXmlValidator().Validate(package);
        }

        var after = ReadParts(stream);
        await Assert.That(after.Keys).IsEquivalentTo(before.Keys);
        await Assert.That(after.Where(_ => !_.Value.SequenceEqual(before[_.Key])).Select(_ => _.Key)).IsEmpty();
    }

    [Test]
    public async Task OnlyChangedPartsAreRewritten()
    {
        const string header = $"<w:hdr xmlns:w='{w}'><w:p /></w:hdr>";
        using var stream = CreateDocument();
        string name;
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var part = document.MainDocumentPart!.AddNewPart<HeaderPart>();
            part.FeedData(new MemoryStream(Encoding.UTF8.GetBytes(header)));
            name = part.Uri.ToString();
        }

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            ReadEverything(document.MainDocumentPart!.HeaderParts.Single().Header!);
            document.MainDocumentPart.Document!.Body!.AppendChild(new Paragraph());
        }

        await Assert.That(ReadPart(stream, name)).IsEqualTo(header);
        await Assert.That(ReadPart(stream, "/word/document.xml")).IsNotEqualTo(documentXml);
    }

    [Test]
    public async Task ExplicitlySavingTheRootAlwaysWrites()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            document.MainDocumentPart!.Document!.Save();
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).IsNotEqualTo(documentXml);
    }

    public static IEnumerable<Func<(string, Action<Document>)>> DocumentChanges()
    {
        (string, Action<Document>)[] changes =
        [
            // Children
            ("AppendChild", _ => _.Body!.AppendChild(new Paragraph())),
            ("Append", _ => _.Body!.Append(new Paragraph(), new Paragraph())),
            ("AddChild", _ => First<Run>(_).RunProperties!.AddChild(new Italic())),
            ("InsertAfter", _ => _.Body!.InsertAfter(new Paragraph(), _.Body.FirstChild)),
            ("InsertAfterSelf", _ => _.Body!.FirstChild!.InsertAfterSelf(new Paragraph())),
            ("InsertBefore", _ => _.Body!.InsertBefore(new Paragraph(), _.Body.LastChild)),
            ("InsertBeforeSelf", _ => _.Body!.LastChild!.InsertBeforeSelf(new Paragraph())),
            ("InsertAt", _ => _.Body!.InsertAt(new Paragraph(), 1)),
            ("PrependChild", _ => _.Body!.PrependChild(new Paragraph())),
            ("GetOrAddFirstChild", _ => _.Body!.GetOrAddFirstChild<SdtBlock>()),
            ("RemoveChild", _ => _.Body!.RemoveChild(_.Body.FirstChild)),
            ("Remove", _ => First<Bold>(_).Remove()),
            ("Remove comment", _ => _.Descendants<OpenXmlMiscNode>().First().Remove()),
            ("RemoveAllChildren", _ => _.Body!.RemoveAllChildren()),
            ("RemoveAllChildren of a type", _ => _.Body!.RemoveAllChildren<Paragraph>()),
            ("ReplaceChild", _ => _.Body!.ReplaceChild(new Paragraph(), _.Body.FirstChild)),
            ("InnerXml", _ => _.Body!.InnerXml = $"<w:p xmlns:w='{w}' />"),
            ("Set child property", _ => First<Run>(_).RunProperties!.Italic = new()),
            ("Replace child property", _ => First<Run>(_).RunProperties!.FontSize = new()),
            ("Clear child property", _ => First<Run>(_).RunProperties!.FontSize = null),
            ("Move to another parent", _ => _.Body!.AppendChild((Paragraph) _.Body.RemoveChild(_.Body.FirstChild)!)),
            ("Change while detached", _ =>
            {
                var paragraph = First<Paragraph>(_);
                paragraph.Remove();
                paragraph.RsidParagraphAddition = "00B22222";
                _.Body!.PrependChild(paragraph);
            }),

            // Text
            ("Text", _ => First<Text>(_).Text = "changed"),
            ("Text next to an element", _ => _.Descendants<Text>().Last().Text = "changed"),
            ("RemoveAllChildren of text", _ => First<Text>(_).RemoveAllChildren()),
            ("InnerXml of text", _ => _.Descendants<Text>().Last().InnerXml = ""),
            ("InnerXml of a leaf", _ => First<Justification>(_).InnerXml = ""),

            // Attributes
            ("Set attribute", _ => First<Paragraph>(_).RsidParagraphProperties = "00B22222"),
            ("Replace attribute", _ => First<Paragraph>(_).RsidParagraphAddition = "00B22222"),
            ("Clear attribute", _ => First<Paragraph>(_).RsidParagraphAddition = null),
            ("Share a loaded attribute", _ => First<Paragraph>(_).RsidRunAdditionDefault = First<Paragraph>(_).RsidParagraphAddition),
            ("SetAttribute", _ => First<Bold>(_).SetAttribute(new("w", "val", w, "1"))),
            ("SetAttribute extended", _ => First<Bold>(_).SetAttribute(new("x", "added", "urn:x", "1"))),
            ("SetAttribute replaces extended", _ => First<Paragraph>(_).SetAttribute(new("x", "extended", "urn:x", "2"))),
            ("SetAttribute mc", _ => _.SetAttribute(new("mc", "Ignorable", AlternateContent.MarkupCompatibilityNamespace, "w14"))),
            ("SetAttributes", _ => First<Bold>(_).SetAttributes([new("w", "val", w, "1")])),
            ("RemoveAttribute", _ => First<Bold>(_).RemoveAttribute("val", w)),
            ("RemoveAttribute extended", _ => First<Paragraph>(_).RemoveAttribute("extended", "urn:x")),
            ("RemoveAttribute mc", _ => _.RemoveAttribute("Ignorable", AlternateContent.MarkupCompatibilityNamespace)),
            ("ClearAllAttributes", _ => First<Paragraph>(_).ClearAllAttributes()),
            ("Attribute of an unknown element", _ => First<OpenXmlUnknownElement>(_).SetAttribute(new("", "name", "", "changed"))),

            // Values that are changed themselves, rather than replaced
            ("HexBinaryValue.Value", _ => First<Paragraph>(_).RsidParagraphAddition!.Value = "00B22222"),
            ("HexBinaryValue.InnerText", _ => First<Paragraph>(_).RsidParagraphAddition!.InnerText = "00B22222"),
            ("StringValue.Value", _ => First<FontSize>(_).Val!.Value = "30"),
            ("StringValue.InnerText", _ => First<Indentation>(_).Left!.InnerText = "30"),
            ("UInt32Value.Value", _ => First<PageSize>(_).Width!.Value = 300),
            ("UInt32Value.InnerText", _ => First<PageSize>(_).Width!.InnerText = "300"),
            ("OnOffValue.Value", _ => First<Bold>(_).Val!.Value = true),
            ("EnumValue.Value", _ => First<Justification>(_).Val!.Value = JustificationValues.Right),
            ("EnumValue.InnerText", _ => First<Justification>(_).Val!.InnerText = "right"),
            ("Value that was read first", _ =>
            {
                var width = First<PageSize>(_).Width;
                width!.Value += 1;
            }),
            ("Value of an attribute that was set", _ =>
            {
                First<Paragraph>(_).SetAttribute(new("w", "rsidR", w, "00B22222"));
                First<Paragraph>(_).RsidParagraphAddition!.Value = "00C33333";
            }),
            ("SetAttribute after the value was read", _ =>
            {
                var paragraph = First<Paragraph>(_);
                Use(paragraph.RsidParagraphAddition!);
                paragraph.SetAttribute(new("w", "rsidR", w, "00B22222"));
            }),
            ("Value that was read before and after SetAttribute", _ =>
            {
                var paragraph = First<Paragraph>(_);
                var before = paragraph.RsidParagraphAddition!;
                paragraph.SetAttribute(new("w", "rsidR", w, "00B22222"));
                before.Value = "00C33333";
            }),

            // Namespaces and markup compatibility
            ("AddNamespaceDeclaration", _ => _.AddNamespaceDeclaration("y", "urn:y")),
            ("RemoveNamespaceDeclaration", _ => _.RemoveNamespaceDeclaration("unused")),
            ("Set MCAttributes", _ => _.MCAttributes = new()
            {
                Ignorable = "w14"
            }),
            ("Clear MCAttributes", _ => _.MCAttributes = null),
            ("Set mc attribute", _ => _.MCAttributes!.PreserveElements = "x:unknown"),
            ("Clear mc attribute", _ => _.MCAttributes!.Ignorable = null),
            ("Value of mc attribute", _ => _.MCAttributes!.Ignorable!.Value = "w14")
        ];

        return changes.Select(_ => new Func<(string, Action<Document>)>(() => _));
    }

    [Test]
    [MethodDataSource(nameof(DocumentChanges))]
    public async Task ChangesAreSaved(string name, Action<Document> change)
    {
        using var stream = CreateDocument();
        string original;
        string expected;

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document;
            original = root!.OuterXml;
            change(root);
            expected = root.OuterXml;
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(expected).IsNotEqualTo(original).Because(name);
            await Assert.That(document.MainDocumentPart!.Document!.OuterXml).IsEqualTo(expected).Because(name);
        }
    }

    public static IEnumerable<Func<(string, Action<Worksheet>)>> WorksheetChanges()
    {
        (string, Action<Worksheet>)[] changes =
        [
            ("Add to a list", _ => First<Row>(_).Spans!.Items.Add("5:6")),
            ("Remove from a list", _ => First<Row>(_).Spans!.Items.Remove(First<Row>(_).Spans!.Items.First())),
            ("Item of a list", _ => First<Row>(_).Spans!.Items.First().Value = "5:6"),
            ("InnerText of a list", _ => First<Row>(_).Spans!.InnerText = "5:6"),
            ("CellValue", _ => First<Cell>(_).CellValue!.Text = "changed"),
            ("Replace CellValue", _ => First<Cell>(_).CellValue = new("changed")),
            ("Cell style", _ => First<Cell>(_).StyleIndex!.Value = 2),
            ("Cell type", _ => First<Cell>(_).DataType!.Value = CellValues.Number),
            ("Cell reference", _ => First<Cell>(_).CellReference!.Value = "B1")
        ];

        return changes.Select(_ => new Func<(string, Action<Worksheet>)>(() => _));
    }

    [Test]
    [MethodDataSource(nameof(WorksheetChanges))]
    public async Task WorksheetChangesAreSaved(string name, Action<Worksheet> change)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            workbook.Workbook = new();
            workbook.AddNewPart<WorksheetPart>().FeedData(new MemoryStream(Encoding.UTF8.GetBytes(worksheetXml)));
        }

        string original;
        string expected;

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var root = document.WorkbookPart!.WorksheetParts.Single().Worksheet;
            original = root!.OuterXml;
            change(root);
            expected = root.OuterXml;
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(expected).IsNotEqualTo(original).Because(name);
            await Assert.That(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.OuterXml).IsEqualTo(expected).Because(name);
        }
    }

    /// <summary>
    /// The ways to read a list value. Some of them parse the items, and some keep the text that was written for them.
    /// </summary>
    static readonly (string Name, Action<ListValue<StringValue>> Read)[] listReads =
    [
        ("Nothing", _ =>
        {
        }),
        ("HasValue", _ => Use(_.HasValue)),
        ("IsValid", _ => Use(_.IsValid)),
        ("InnerText", _ => Use(_.InnerText!)),
        ("Items", _ => Use(_.Items.Count)),
        ("foreach", _ => Use(_.Count())),
        ("Clone", _ => Use(_.Clone())),
        ("HasValue, then Items", _ => Use(_.HasValue, _.Items.Count)),
        ("Items, then InnerText", _ => Use(_.Items.Count, _.InnerText!)),
        ("Items, then ToString", _ => Use(_.Items.Count, _.ToString()!)),
        ("Items, then Clone", _ => Use(_.Items.Count, _.Clone())),
        ("foreach, then IsValid and InnerText", _ => Use(_.Count(), _.IsValid, _.InnerText!))
    ];

    static void Use(params object[] values) => GC.KeepAlive(values);

    public static IEnumerable<Func<(string, Action<ListValue<StringValue>>)>> ListReads() =>
        listReads.Select(_ => new Func<(string, Action<ListValue<StringValue>>)>(() => _));

    public static IEnumerable<Func<(string, Action<ListValue<StringValue>>, bool, bool)>> ListItemChanges()
    {
        foreach (var read in listReads)
        {
            foreach (var takeItemFirst in new[]
                     {
                         false,
                         true
                     })
            {
                foreach (var readTextAfterwards in new[]
                         {
                             false,
                             true
                         })
                {
                    yield return () => (read.Name, read.Read, takeItemFirst, readTextAfterwards);
                }
            }
        }
    }

    static MemoryStream CreateWorkbook()
    {
        var stream = new MemoryStream();
        using var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        workbook.Workbook = new();
        workbook.AddNewPart<WorksheetPart>().FeedData(new MemoryStream(Encoding.UTF8.GetBytes(worksheetXml)));

        return stream;
    }

    /// <summary>
    /// An item of a list doesn't know its list. However the list was read before, changing an item has to be saved.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(ListItemChanges))]
    public async Task ChangedItemOfAListIsSaved(string name, Action<ListValue<StringValue>> read, bool takeItemFirst, bool readTextAfterwards)
    {
        using var stream = CreateWorkbook();

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var spans = First<Row>(document.WorkbookPart!.WorksheetParts.Single().Worksheet!).Spans!;
            var taken = takeItemFirst ? spans.Items.First() : null;
            read(spans);
            (taken ?? spans.Items.First()).Value = "5:6";

            await Assert.That(spans.IsAsLoaded).IsFalse().Because(name);

            if (readTextAfterwards)
            {
                // Reading the text writes it for the changed items, which must not hide the change
                await Assert.That(spans.InnerText).IsEqualTo("5:6 3:4").Because(name);
                await Assert.That(spans.IsAsLoaded).IsFalse().Because(name);
            }
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            var spans = First<Row>(document.WorkbookPart!.WorksheetParts.Single().Worksheet!).Spans;
            await Assert.That(spans!.InnerText).IsEqualTo("5:6 3:4").Because(name);
        }
    }

    /// <summary>
    /// Reading the items of a list used to count as a change.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(ListReads))]
    public async Task ReadingAListDoesNotRewriteThePart(string name, Action<ListValue<StringValue>> read)
    {
        using var stream = CreateWorkbook();

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var spans = First<Row>(document.WorkbookPart!.WorksheetParts.Single().Worksheet!).Spans!;
            read(spans);
            var item = spans.Items.First();
            read(spans);

            await Assert.That(item.Value).IsEqualTo("1:2").Because(name);
            await Assert.That(spans.IsAsLoaded).IsTrue().Because(name);
        }

        await Assert.That(ReadPart(stream, "/xl/worksheets/sheet1.xml")).IsEqualTo(worksheetXml).Because(name);
    }

    /// <summary>
    /// A value that two documents share has to be saved in both.
    /// </summary>
    [Test]
    public async Task ChangingASharedValueSavesBothDocuments()
    {
        using var stream1 = CreateDocument();
        using var stream2 = CreateDocument();

        using (var document1 = WordprocessingDocument.Open(stream1, true))
        using (var document2 = WordprocessingDocument.Open(stream2, true))
        {
            var paragraph1 = First<Paragraph>(document1.MainDocumentPart!.Document!);
            var paragraph2 = First<Paragraph>(document2.MainDocumentPart!.Document!);
            paragraph2.RsidParagraphAddition = paragraph1.RsidParagraphAddition;
            paragraph2.SetAttribute(new("w", "rsidR", w, "00B22222"));
        }

        await Assert.That(ReadPart(stream1, "/word/document.xml")).Contains("00B22222");
        await Assert.That(ReadPart(stream2, "/word/document.xml")).Contains("00B22222");
    }

    /// <summary>
    /// A part that was saved is unchanged again. So each change has to be noticed once more after that.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(DocumentChanges))]
    public async Task ChangesAfterSavingAreSaved(string name, Action<Document> change)
    {
        using var stream = CreateDocument();
        string expected;

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document!;
            ReadEverything(root);
            root.Save();
            await Assert.That(root.IsChanged()).IsFalse().Because(name);

            change(root);
            await Assert.That(root.IsChanged()).IsTrue().Because(name);
            expected = root.OuterXml;
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(document.MainDocumentPart!.Document!.OuterXml).IsEqualTo(expected).Because(name);
        }
    }

    [Test]
    [MethodDataSource(nameof(DocumentChanges))]
    public async Task ChangesAreSavedOnce(string name, Action<Document> change)
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document!;
            change(root);
            await Assert.That(root.IsChanged()).IsTrue().Because(name);

            document.Save();
            await Assert.That(root.IsChanged()).IsFalse().Because(name);

            ReadEverything(root);
            await Assert.That(root.IsChanged()).IsFalse().Because(name);
        }
    }

    [Test]
    [MethodDataSource(nameof(WorksheetChanges))]
    public async Task WorksheetChangesAfterSavingAreSaved(string name, Action<Worksheet> change)
    {
        using var stream = CreateWorkbook();
        string expected;

        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var root = document.WorkbookPart!.WorksheetParts.Single().Worksheet!;

            // The second save is after the items of the list were handed out
            root.Save();
            Use(First<Row>(root).Spans!.Items.First());
            root.Save();
            await Assert.That(root.IsChanged()).IsFalse().Because(name);

            change(root);
            await Assert.That(root.IsChanged()).IsTrue().Because(name);
            expected = root.OuterXml;

            document.Save();
            await Assert.That(root.IsChanged()).IsFalse().Because(name);
        }

        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            await Assert.That(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.OuterXml).IsEqualTo(expected).Because(name);
        }
    }

    [Test]
    public async Task CreatedPartIsSavedOnce()
    {
        using var stream = new MemoryStream();

        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var part = document.AddMainDocumentPart();
            var text = new Text("first");
            var root = new Document(new Body(new Paragraph(new Run(text))
            {
                RsidParagraphAddition = "00A11111"
            }));
            part.Document = root;
            await Assert.That(root.IsChanged()).IsTrue();

            root.Save();
            await Assert.That(root.IsChanged()).IsFalse();

            // Its values were created before the save, and not loaded
            First<Paragraph>(root).RsidParagraphAddition!.Value = "00B22222";
            await Assert.That(root.IsChanged()).IsTrue();

            document.Save();
            await Assert.That(root.IsChanged()).IsFalse();

            text.Text = "changed";
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).Contains("00B22222").And.Contains("changed");
    }

    /// <summary>
    /// Only writing to its own part makes a root unchanged.
    /// </summary>
    [Test]
    public async Task RootSavedElsewhereIsStillChanged()
    {
        using var stream = CreateDocument();
        using var copy = new MemoryStream();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document!;
            First<Text>(root).Text = "changed";
            root.Save(copy);
            await Assert.That(root.IsChanged()).IsTrue();
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).Contains("changed");
    }

    /// <summary>
    /// Each part compares its values with its own last save, whatever the other parts did in the meantime.
    /// </summary>
    [Test]
    public async Task SavingOneDocumentKeepsTheChangesOfOthers()
    {
        using var stream1 = CreateDocument();
        using var stream2 = CreateDocument();

        using (var document1 = WordprocessingDocument.Open(stream1, true))
        using (var document2 = WordprocessingDocument.Open(stream2, true))
        {
            var root1 = document1.MainDocumentPart!.Document!;
            var root2 = document2.MainDocumentPart!.Document!;
            First<Paragraph>(root2).RsidParagraphAddition = First<Paragraph>(root1).RsidParagraphAddition;
            root1.Save();
            root2.Save();

            First<Paragraph>(root2).RsidParagraphAddition!.Value = "00B22222";
            root1.Save();

            await Assert.That(root1.IsChanged()).IsFalse();
            await Assert.That(root2.IsChanged()).IsTrue();
        }

        await Assert.That(ReadPart(stream1, "/word/document.xml")).Contains("00B22222");
        await Assert.That(ReadPart(stream2, "/word/document.xml")).Contains("00B22222");
    }

    [Test]
    public async Task RootMovedToAnotherPartIsSaved()
    {
        using var stream = CreateHeaders();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var part1 = Header(document, "id1");
            var header = part1.Header;
            part1.Header = new(new Paragraph());
            Header(document, "id2").Header = header;
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(Header(document, "id1").Header!.InnerText).IsEqualTo("");
            await Assert.That(Header(document, "id2").Header!.InnerText).IsEqualTo("header 1");
        }
    }

    [Test]
    public async Task RootLoadedFromAnotherPartIsSaved()
    {
        using var stream = CreateHeaders();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            Header(document, "id2").Header!.Load(Header(document, "id1"));
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            await Assert.That(Header(document, "id2").Header!.InnerText).IsEqualTo("header 1");
        }
    }

    [Test]
    public async Task ReloadingDiscardsChanges()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document;
            root!.Body!.RemoveAllChildren();
            root.Reload();
            ReadEverything(root);
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).IsEqualTo(documentXml);
    }

    [Test]
    public async Task ChangesAfterReloadingAreSaved()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var root = document.MainDocumentPart!.Document;
            root!.Reload();
            First<Text>(root).Text = "changed";
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).Contains("changed");
    }

    /// <summary>
    /// Processing markup compatibility changes the elements while they are loaded.
    /// </summary>
    [Test]
    [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly)]
    [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts)]
    public async Task ProcessedMarkupCompatibilityIsSaved(MarkupCompatibilityProcessMode mode)
    {
        using var stream = CreateDocument();
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(mode, FileFormatVersions.Office2007)
        };

        using (var document = WordprocessingDocument.Open(stream, true, settings))
        {
            ReadEverything(document.MainDocumentPart!.Document!);
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).DoesNotContain("x:unknown");
    }

    /// <summary>
    /// Handlers can change the root when it is about to be saved.
    /// </summary>
    [Test]
    public async Task ChangesInASavingEventAreSaved()
    {
        using var stream = CreateDocument();

        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var part = document.MainDocumentPart!;
            part.AddPartRootEventsFeature();
            part.Features.GetRequired<IPartRootEventsFeature>().Change += _ =>
            {
                if (_.Type == EventType.Saving)
                {
                    First<Text>(part.Document!).Text = "changed";
                }
            };
            ReadEverything(part.Document!);
        }

        await Assert.That(ReadPart(stream, "/word/document.xml")).Contains("changed");
    }

    public static IEnumerable<Type> ValueTypes() =>
        typeof(OpenXmlSimpleType).Assembly
            .GetTypes()
            .Where(_ => !_.IsAbstract && typeof(OpenXmlSimpleType).IsAssignableFrom(_))
            .Select(_ =>
            {
                if (!_.IsGenericTypeDefinition)
                {
                    return _;
                }

                if (_ == typeof(EnumValue<>))
                {
                    return typeof(EnumValue<JustificationValues>);
                }

                return _.MakeGenericType(typeof(StringValue));
            });

    /// <summary>
    /// So that a value type can't be added that doesn't notice its changes.
    /// </summary>
    [Test]
    [MethodDataSource(nameof(ValueTypes))]
    public async Task ValuesNoticeTheirChanges(Type type)
    {
        const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance;
        var properties = type.GetProperties(flags).Where(_ => _.CanWrite).ToArray();
        await Assert.That(properties).IsNotEmpty();

        foreach (var property in properties)
        {
            var value = (OpenXmlSimpleType) Activator.CreateInstance(type)!;
            await Assert.That(value.IsAsLoaded).IsFalse();
            value.InnerText = ValidText(type);
            value.MarkAsLoaded();

            var current = property.GetValue(value);
            _ = value.HasValue;
            _ = value.InnerText;
            _ = value.IsValid;
            _ = value.ToString();
            _ = value.Clone();
            await Assert.That(value.IsAsLoaded).IsTrue();

            property.SetValue(value, current);
            await Assert.That(value.IsAsLoaded).IsFalse();
        }
    }

    [Test]
    public async Task MarkupCompatibilityAttributesNoticeTheirChanges()
    {
        var properties = typeof(MarkupCompatibilityAttributes).GetProperties(BindingFlags.Public | BindingFlags.Instance);
        await Assert.That(properties).IsNotEmpty();

        foreach (var property in properties)
        {
            var attributes = new MarkupCompatibilityAttributes();
            await Assert.That(attributes.IsAsLoaded).IsFalse();

            property.SetValue(attributes, new StringValue("w14"));
            attributes.MarkAsLoaded();
            await Assert.That(attributes.IsAsLoaded).IsTrue();

            ((StringValue) property.GetValue(attributes)!).Value = "w15";
            await Assert.That(attributes.IsAsLoaded).IsFalse();

            attributes.MarkAsLoaded();
            property.SetValue(attributes, null);
            await Assert.That(attributes.IsAsLoaded).IsFalse();
        }
    }

    static string ValidText(Type type)
    {
        if (type == typeof(EnumValue<JustificationValues>))
        {
            return "left";
        }

        if (type == typeof(DateTimeValue))
        {
            return "2026-01-02T03:04:05Z";
        }

        if (type == typeof(TrueFalseValue) || type == typeof(TrueFalseBlankValue))
        {
            return "true";
        }

        return "1";
    }

    static T First<T>(OpenXmlElement element)
        where T : OpenXmlElement =>
        element.Descendants<T>().First();

    static HeaderPart Header(WordprocessingDocument document, string id) =>
        (HeaderPart) document.MainDocumentPart!.GetPartById(id);

    static void ReadEverything(OpenXmlElement root)
    {
        _ = root.OuterXml;
        _ = root.InnerText;
        foreach (var element in root.Descendants().Prepend(root))
        {
            _ = element.HasChildren;
            _ = element.Parent;
            _ = element.NextSibling();
            _ = element.InnerText;
            _ = element.LocalName;

            _ = element.HasAttributes;
            _ = element.GetAttributes();
            _ = element.ExtendedAttributes.Count();
            _ = element.NamespaceDeclarations.Count();
            _ = element.MCAttributes;
            _ = element.Prefix;

            // The value of an attribute is only created from its text when it is read
            foreach (var attribute in element.ParsedState.Attributes)
            {
                _ = attribute.Value;
            }
        }
    }

    static OpenXmlPackage Open(Stream stream, string name) =>
        Path.GetExtension(name) switch
        {
            ".docx" => WordprocessingDocument.Open(stream, true),
            ".xlsx" => SpreadsheetDocument.Open(stream, true),
            _ => PresentationDocument.Open(stream, true)
        };

    static MemoryStream CreateDocument()
    {
        var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        document.AddMainDocumentPart().FeedData(new MemoryStream(Encoding.UTF8.GetBytes(documentXml)));

        return stream;
    }

    static MemoryStream CreateHeaders()
    {
        var stream = CreateDocument();
        using var document = WordprocessingDocument.Open(stream, true);
        for (var index = 1; index <= 2; index++)
        {
            document.MainDocumentPart!.AddNewPart<HeaderPart>($"id{index}").Header =
                new(new Paragraph(new Run(new Text($"header {index}"))));
        }

        return stream;
    }

    static string ReadPart(Stream stream, string uri) =>
        Encoding.UTF8.GetString(ReadParts(stream)[uri]);

    static Dictionary<string, byte[]> ReadParts(Stream stream)
    {
        stream.Position = 0;
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);
        return package.GetParts().ToDictionary(
            _ => _.Uri.ToString(),
            _ =>
            {
                using var part = _.GetStream(FileMode.Open, FileAccess.Read);
                using var copy = new MemoryStream();
                part.CopyTo(copy);
                return copy.ToArray();
            });
    }
}
