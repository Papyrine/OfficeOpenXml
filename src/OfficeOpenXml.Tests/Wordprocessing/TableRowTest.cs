// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Wordprocessing
{
    public class TableRowTest
    {
        [Test]
        public async Task TableCellsTest()
        {
            // Arrange
            var table = new Table();

            // Create table rows and cells
            var tr = table.AppendChild(new TableRow());
            var tc1 = tr.AppendChild(new TableCell(new TableCellProperties(
                new TableCellWidth
                {
                    Type = TableWidthUnitValues.Dxa,
                    Width = "2400"
                })));
            tc1.AppendChild(new Paragraph(new Run(new Text("Text 0"))));

            var tc2 = tr.AppendChild(new TableCell(new TableCellProperties(
               new TableCellWidth
               {
                   Type = TableWidthUnitValues.Dxa,
                   Width = "2400"
               })));
            tc2.AppendChild(new Paragraph(new Run(new Text("Text 1"))));

            var i = 0;

            // List to store row cells
            var cells = new List<TableCell>
            {
                tc1,
                tc2
            };

            // Assert
            foreach (var cell in tr.TableCells.ToList())
            {
                await Assert.That(cell).IsTypeOf<TableCell>();
                await Assert.That(cell).IsEqualTo(cells[i]);
                await Assert.That(cell.InnerText).IsEqualTo("Text " + i.ToString());
                i++;
            }
        }

        [Test]
        public async Task TableRowsShouldBeEmptyRowsAreAdded()
        {
            // Arrange
            var table = new Table();
            var tr = table.AppendChild(new TableRow());

            // Assert
            await Assert.That(tr.TableCells).IsNotNull();
            await Assert.That(tr.TableCells).IsEmpty();
        }
    }
}
