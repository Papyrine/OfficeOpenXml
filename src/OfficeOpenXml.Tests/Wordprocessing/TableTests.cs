// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

public class TableTests
{
    [Test]
    public async Task TablePropertiesGetterAndSetterTest()
    {
        // Arrange
        var table = new Table();
        var tableProperties = new TableProperties(new TableBorders(
        new TopBorder
        {
            Val =
            new(BorderValues.Single),
            Size = 24,
        },
        new BottomBorder
        {
            Val =
            new(BorderValues.Single),
            Size = 24,
        }));

        // Act
        table.AppendChild(tableProperties);

        // Assert
        await Assert.That(table.TableProperties).IsNotNull();
        await Assert.That(table.TableProperties).IsEqualTo(tableProperties);
    }

    [Test]
    public async Task TableGridsGetterAndSetterTest()
    {
        // Arrange
        var table = new Table();
        var tableGrid = new TableGrid(new GridColumn(), new GridColumn(), new GridColumn());

        // Act
        table.AppendChild(tableGrid);

        // Assert
        await Assert.That(table.TableGrid).IsNotNull();
        await Assert.That(table.TableGrid).IsEqualTo(tableGrid);
    }

    [Test]
    public async Task TableRowsTest()
    {
        // Arrange
        var table = new Table();

        // Create table row and cells
        var tr = table.AppendChild(new TableRow());
        var tc1 = tr.AppendChild(new TableCell(new TableCellProperties(
            new TableCellWidth
            {
                Type = TableWidthUnitValues.Dxa,
                Width = "2400"
            })));
        tc1.AppendChild(new Paragraph(new Run(new Text("Text 1"))));

        // Specify the table cell content.
        var tc2 = tr.AppendChild(new TableCell(new TableCellProperties(
            new TableCellWidth
            {
                Type = TableWidthUnitValues.Dxa,
                Width = "2400"
            })));
        tc2.AppendChild(new Paragraph(new Run(new Text("Text 2"))));

        // Create table row and cells
        var tr2 = table.AppendChild(new TableRow());
        var tc3 = tr2.AppendChild(new TableCell(new TableCellProperties(
            new TableCellWidth
            {
                Type = TableWidthUnitValues.Dxa,
                Width = "2400"
            })));
        tc3.AppendChild(new Paragraph(new Run(new Text("Text 3"))));

        // Specify the table cell content.
        var tc4 = tr2.AppendChild(new TableCell(new TableCellProperties(
            new TableCellWidth
            {
                Type = TableWidthUnitValues.Dxa,
                Width = "2400"
            })));
        tc4.AppendChild(new Paragraph(new Run(new Text("Text 4"))));

        // List to store table rows
        List<TableRow> rows = [tr, tr2];

        // Adding a row to a copy of the rows doesn't add it to the table
        table.TableRows.ToList().Add(new());

        // Assert
        await Assert.That(table.TableRows).IsNotNull();
        await Assert.That(table.TableRows.Count()).IsEqualTo(rows.Count);
        var i = 0;
        foreach (var row in table.TableRows.ToList())
        {
            await Assert.That(row).IsTypeOf<TableRow>();
            await Assert.That(row).IsEqualTo(rows[i]);
            i++;
        }

        await Assert.That(table.TableRows.Count()).IsEqualTo(rows.Count);
    }

    [Test]
    public async Task TableRowsShouldBeEmptyWhenNoCellsAreAdded()
    {
        // Arrange
        var table = new Table();

        // Assert
        await Assert.That(table.TableRows).IsNotNull();
        await Assert.That(table.TableRows).IsEmpty();
    }

    /// <summary>
    /// The standard has the width and the type of a margin as optional, and Word reads one without them.
    /// </summary>
    [Test]
    public async Task MarginsCanBeWithoutWidthAndType()
    {
        var margins = new TableCellMarginDefault(
            new TopMargin(),
            new StartMargin(),
            new BottomMargin(),
            new EndMargin());

        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(margins)).IsEmpty();
    }
}
