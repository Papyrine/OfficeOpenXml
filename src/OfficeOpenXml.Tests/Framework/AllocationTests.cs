#nullable enable

#if NET

using OfficeOpenXml.Features;
using OfficeOpenXml.Wordprocessing;
using Cell = OfficeOpenXml.Spreadsheet.Cell;
using CellValue = OfficeOpenXml.Spreadsheet.CellValue;

namespace OfficeOpenXml.Framework.Tests;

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
