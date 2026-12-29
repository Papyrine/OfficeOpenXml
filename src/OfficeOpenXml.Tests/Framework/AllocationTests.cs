#if NET
using Spreadsheet = OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Wordprocessing;
using Cell = OfficeOpenXml.Spreadsheet.Cell;
using CellValue = OfficeOpenXml.Spreadsheet.CellValue;
using CellValues = OfficeOpenXml.Spreadsheet.CellValues;
using Row = OfficeOpenXml.Spreadsheet.Row;

/// <summary>
/// Things that are done for every element, so they shouldn't allocate.
/// </summary>
public class AllocationTests
{
    [Test]
    public async Task ComparingSchemaTypes()
    {
        var left = new RunProperties().Metadata.Type;
        var right = new RunProperties().Metadata.Type;

        await Assert.That(left == right).IsTrue();
        await Assert.That(Allocated(() => _ = left == right)).IsEqualTo(0);
    }

    [Test]
    public async Task ComparingEvents()
    {
        var left = new FeatureEventArgs<int>(EventType.Added, 1);
        var right = new FeatureEventArgs<int>(EventType.Added, 1);

        await Assert.That(left).IsEqualTo(right);
        await Assert.That(left).IsNotEqualTo(new(EventType.Added, 2));
        await Assert.That(left).IsNotEqualTo(new(EventType.Removed, 1));
        await Assert.That(Allocated(() => _ = left == right)).IsEqualTo(0);
    }

    [Test]
    public async Task GettingAChildProperty()
    {
        var properties = new RunProperties(new Bold(), new FontSize());
        var cell = new Cell(new CellValue("1"));

        await Assert.That(Allocated(() => _ = properties.FontSize)).IsEqualTo(0);
        await Assert.That(Allocated(() => _ = properties.Italic)).IsEqualTo(0);
        await Assert.That(Allocated(() => _ = cell.CellValue)).IsEqualTo(0);
    }

    [Test]
    public async Task HasAttributesOfElementsWithoutAny()
    {
        // The first call for each element is the one that matters
        var paragraphs = Enumerable.Range(0, 100).Select(_ => new Paragraph()).ToArray();
        var index = 0;

        await Assert.That(Allocated(() => _ = paragraphs[index++].HasAttributes)).IsEqualTo(0);
        await Assert.That(paragraphs[0].HasAttributes).IsFalse();
        await Assert.That(paragraphs[0].GetAttributes()).IsEmpty();
    }

    [Test]
    public async Task ElementsThatAreReadHaveNoFeatureCollection()
    {
        // One for each element adds up in a large document. Getting Features creates it, so that only allocates for an
        // element that was read without one.
        var cells = ReadCells("""<x:c r="A1" t="s"><x:v>3</x:v></x:c>""");
        var index = 0;
        var valueIndex = 0;

        await Assert.That(cells[0].CellReference!.Value).IsEqualTo("A1");
        await Assert.That(cells[0].DataType!.Value).IsEqualTo(CellValues.SharedString);
        await Assert.That(cells[0].CellValue!.Text).IsEqualTo("3");
        await Assert.That(Allocated(() => _ = cells[index++].Features)).IsGreaterThan(0);
        await Assert.That(Allocated(() => _ = cells[valueIndex++].CellValue!.Features)).IsGreaterThan(0);

        // Nothing more once it is there
        index = 0;
        await Assert.That(Allocated(() => _ = cells[index++].Features)).IsEqualTo(0);
    }

    [Test]
    public async Task ElementsThatAreReadWithoutAttributesHaveNoRoomForThem()
    {
        // An element looks up its metadata to create its children. That shouldn't make room for attributes, which
        // getting one of them does.
        var cells = ReadCells("<x:c><x:v>3</x:v></x:c>");
        var index = 0;

        await Assert.That(cells[0].CellValue!.Text).IsEqualTo("3");
        await Assert.That(Allocated(() => _ = cells[index++].CellReference)).IsGreaterThan(0);
        await Assert.That(cells[0].CellReference).IsNull();

        index = 0;
        await Assert.That(Allocated(() => _ = cells[index++].CellReference)).IsEqualTo(0);
    }

    [Test]
    public async Task ClonesWithoutSchemaAttributesHaveNoRoomForThem()
    {
        // An element can have attributes without any of those in its schema, and its clone would never use the room
        var clones = ReadCells("""<x:c xmlns:other="urn:other" other:name="1"><x:v>3</x:v></x:c>""")
            .Select(_ => (Cell) _.CloneNode(true))
            .ToArray();
        var index = 0;

        await Assert.That(clones[0].GetAttribute("name", "urn:other").Value).IsEqualTo("1");
        await Assert.That(clones[0].CellValue!.Text).IsEqualTo("3");
        await Assert.That(Allocated(() => _ = clones[index++].CellReference)).IsGreaterThan(0);
    }

    [Test]
    public async Task WritingAStartTagDoesNotListTheAttributes()
    {
        // A worksheet that is written with OpenXmlWriter does this for every row and cell
        var row = new Row
        {
            RowIndex = 1,
        };
        var cell = new Cell
        {
            CellReference = "A1",
            StyleIndex = 1,
        };
        using var writer = OpenXmlWriter.Create(Stream.Null);

        writer.WriteStartElement(new Spreadsheet.SheetData());

        var allocated = Allocated(() =>
        {
            writer.WriteStartElement(row);
            writer.WriteStartElement(cell);
            writer.WriteEndElement();
            writer.WriteEndElement();
        });

        await Assert.That(allocated).IsEqualTo(0);
    }

    [Test]
    public async Task GetAttributesMakesRoomForTheAttributesThatAreSet()
    {
        // A row can have 13 attributes and a cell 6. A list with room for all of them took 472 and 248 bytes.
        var row = new Row
        {
            RowIndex = 1,
        };
        var cell = new Cell
        {
            CellReference = "A1",
            StyleIndex = 1,
        };
        cell.SetAttribute(new("x", "custom", "urn:custom", "value"));

        await Assert.That(row.GetAttributes().Select(_ => _.LocalName)).IsEquivalentTo(["r"], CollectionOrdering.Matching);
        await Assert.That(cell.GetAttributes().Select(_ => _.LocalName)).IsEquivalentTo(["r", "s", "custom"], CollectionOrdering.Matching);

        // The list, and an array with 32 bytes for each attribute
        await Assert.That(Allocated(() => row.GetAttributes()) / 50).IsEqualTo(88);
        await Assert.That(Allocated(() => cell.GetAttributes()) / 50).IsEqualTo(152);
    }

    [Test]
    public async Task AppendingOneElementCreatesNoArray()
    {
        var run = new Run();
        var text = new Text("text");

        var allocated = Allocated(() =>
        {
            run.Append(text);
            text.Remove();
        });

        await Assert.That(allocated).IsEqualTo(0);
        await Assert.That(run.HasChildren).IsFalse();
    }

    [Test]
    public async Task InnerTextOfAnElementWithOneChildIsThatOfTheChild()
    {
        // A run with its text, and a paragraph with one run. The text was copied through a StringBuilder for each of
        // them, which took 144 bytes for the run and 288 for the paragraph.
        var text = new Text("some text");
        var paragraph = new Paragraph(new Run(text));
        var empty = new Run();

        await Assert.That(paragraph.InnerText).IsSameReferenceAs(text.Text);
        await Assert.That(empty.InnerText).IsSameReferenceAs(string.Empty);
        await Assert.That(Allocated(() => _ = paragraph.InnerText)).IsEqualTo(0);
        await Assert.That(Allocated(() => _ = empty.InnerText)).IsEqualTo(0);
    }

    [Test]
    public async Task InnerTextIsNotCopiedForEachLevel()
    {
        // Children without text, such as the properties, don't count
        var text = new Text("some text");
        var run = new Run(new RunProperties(new Bold(), new Italic()), text);

        await Assert.That(run.InnerText).IsSameReferenceAs(text.Text);
        await Assert.That(Allocated(() => _ = run.InnerText)).IsEqualTo(0);

        // Each level used to copy the text of the one below it, so ten more levels took ten times as much
        var row = new TableRow(CellWithRuns(), CellWithRuns());
        var nested = new TableRow(CellWithRuns(), CellWithRuns());

        for (var i = 0; i < 10; i++)
        {
            nested = new(new TableRowProperties(), new TableCell(new TableCellProperties(), new Table(new TableProperties(), nested)));
        }

        await Assert.That(nested.InnerText).IsEqualTo("one two one two ");
        await Assert.That(Allocated(() => _ = nested.InnerText)).IsEqualTo(Allocated(() => _ = row.InnerText));

        static TableCell CellWithRuns() => new(new Paragraph(new Run(new Text("one ")), new Run(new Text("two "))));
    }

    [Test]
    public async Task LimitsAreOnlyFormattedForAnError()
    {
        // Every styled cell has a value with limits, and two strings were made for each of them
        var column = new Spreadsheet.Column
        {
            Min = 1,
            Max = 1,
        };
        var constraints = column.Metadata.Constraints.OfType<AttributeValueRangeConstraint>().ToArray();
        var context = new ValidationContext(new OpenXmlNamespaceResolver());
        context.Stack.Push(element: column);

        await Assert.That(constraints).IsNotEmpty();
        await Assert.That(Allocated(() =>
        {
            foreach (var constraint in constraints)
            {
                constraint.Validate(context);
            }
        })).IsEqualTo(0);
        await Assert.That(context.Errors).IsEmpty();
    }

    [Test]
    public async Task AttributesThatExcludeEachOtherAreOnlyNamedForAnError()
    {
        // A tab colour can have one of four attributes. Their names were put together each time one was validated,
        // which took about 2 KB, and they are only needed for an error.
        var properties = new Spreadsheet.SheetProperties("""<x:sheetPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:tabColor rgb="FF000000" /></x:sheetPr>""");
        var tabColor = properties.TabColor!;
        var constraint = tabColor.Metadata.Constraints.OfType<AttributeMutualExclusive>().Single();
        var context = new ValidationContext(new OpenXmlNamespaceResolver());
        context.Stack.Push(element: tabColor);

        await Assert.That(Allocated(() => constraint.Validate(context))).IsEqualTo(0);
        await Assert.That(context.Errors).IsEmpty();

        // The attribute was counted without creating its value
        await Assert.That(tabColor.ParsedState.Attributes.GetProperty(nameof(Spreadsheet.TabColor.Rgb)).RawValue).IsTypeOf<string>();
    }

    [Test]
    public async Task ResettingAMatchDoesNotCreateExpectedChildren()
    {
        // Validation resets a match before each particle that it tries. What was expected is only needed for an error,
        // but resetting created an object for it, to clear it.
        var element = new Paragraph();
        var matches = Enumerable.Range(0, 60).Select(_ => new ParticleMatchInfo()).ToArray();
        var index = 0;

        await Assert.That(Allocated(() => matches[index++].Reset(element))).IsEqualTo(0);

        // It still clears what was expected
        var match = matches[0];
        match.ExpectedChildren.Add("urn:expected");
        await Assert.That(match.ExpectedChildren.Count).IsEqualTo(1);
        match.Reset(element);
        await Assert.That(match.ExpectedChildren.Count).IsEqualTo(0);
    }

    [Test]
    public async Task MatchingValidChildrenDoesNotAllocate()
    {
        // Validation created an object for nearly every particle that it tried, to hold what it matched
        var cell = new TableCell(new TableCellProperties(), new Paragraph(new ParagraphProperties(), new Run(new Text("a")), new Run(new Break())));
        var table = new Table(new TableProperties(), new TableGrid(new GridColumn()), new TableRow(cell), new TableRow(cell.CloneNode(true)));

        foreach (var element in table.Descendants<OpenXmlCompositeElement>().Prepend(table).Where(_ => _.HasChildren))
        {
            var context = new ValidationContext(new OpenXmlNamespaceResolver());
            context.Stack.Push(element: element);
            var validator = (ParticleValidator)context.GetParticleConstraint()!.ParticleValidator!;

            await Assert.That(Allocated(() => validator.Validate(context))).IsEqualTo(0).Because(element.LocalName);
            await Assert.That(context.Errors).IsEmpty();
        }
    }

    // More cells than Allocated makes calls, so that each call gets a cell that wasn't used yet
    static Cell[] ReadCells(string cell)
    {
        var cells = string.Concat(Enumerable.Repeat(cell, 60));
        var row = new Row($"""<x:row xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{cells}</x:row>""");

        return row.Elements<Cell>().ToArray();
    }

    static long Allocated(Action action)
    {
        // Leaves out what is only created once
        action();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < 50; i++)
        {
            action();
        }

        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
}

#endif
