
/// <summary>
/// Conditional table formatting — what makes a table style more than a set of borders.
/// </summary>
public class TableStyleTests
{
    [Test]
    public async Task ConditionalBlocksAreWrittenAndReadBack()
    {
        using var document = WDocument.Create();
        document.Styles.Add(
            WStyleKind.Table,
            "Branded",
            "Branded",
            style =>
            {
                style.TableFormat.Borders.SetAll(WBorderStyle.Single, WLength.FromPoints(0.5));
                style.Conditional(
                    WTableStyleArea.FirstRow,
                    _ =>
                    {
                        _.Font.Bold = true;
                        _.CellFormat.Shading.BackgroundColor = WColor.FromRgb(0x223344);
                    });
                style.Conditional(
                    WTableStyleArea.Band1Horizontal,
                    _ => _.CellFormat.Shading.BackgroundColor = WColor.FromRgb(0xEEEEEE));
            });

        var bytes = DocumentAssert.IsValid(document);

        using var read = WDocumentView.Open(bytes);
        var conditionals = read.Styles["Branded"]!.Value.ConditionalFormats.ToList();

        await Assert.That(conditionals.Select(_ => _.Area)).IsEquivalentTo([WTableStyleArea.FirstRow, WTableStyleArea.Band1Horizontal], CollectionOrdering.Matching);
        await Assert.That(conditionals[0].Font.Bold.IsOn).IsTrue();
        await Assert.That(conditionals[0].CellFormat.Shading.BackgroundColor).IsEqualTo(WColor.FromRgb(0x223344));
        await Assert.That(conditionals[1].CellFormat.Shading.BackgroundColor).IsEqualTo(WColor.FromRgb(0xEEEEEE));
    }

    [Test]
    public async Task AskingForTheSameAreaTwiceConfiguresTheSameBlock()
    {
        using var document = WDocument.Create();
        var style = document.Styles.Add(WStyleKind.Table, "Branded");
        style.Conditional(WTableStyleArea.FirstRow).Font.Bold = true;
        style.Conditional(WTableStyleArea.FirstRow).Font.AllCaps = true;

        var bytes = DocumentAssert.IsValid(document);
        using var read = WDocumentView.Open(bytes);

        var conditional = read.Styles["Branded"]!.Value.ConditionalFormats.Single();
        await Assert.That(conditional.Font.Bold.IsOn).IsTrue();
        await Assert.That(conditional.Font.AllCaps.IsOn).IsTrue();
    }

    [Test]
    public async Task TheCornerCellsMapToWordsCompassNames()
    {
        using var document = WDocument.Create();
        var style = document.Styles.Add(WStyleKind.Table, "Corners");
        style.Conditional(WTableStyleArea.TopLeftCell).Font.Bold = true;
        style.Conditional(WTableStyleArea.BottomRightCell).Font.Italic = true;

        var xml = DocumentAssert.PartXml(document, "styles")!;
        await Assert.That(xml).Contains("w:type=\"nwCell\"");
        await Assert.That(xml).Contains("w:type=\"seCell\"");

        using var read = WDocumentView.Open(document.ToArray());
        await Assert.That(
            read.Styles["Corners"]!.Value.ConditionalFormats.Select(_ => _.Area))
            .IsEquivalentTo([WTableStyleArea.TopLeftCell, WTableStyleArea.BottomRightCell], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FormattingTheSchemaForbidsInAnOverrideThrows()
    {
        // Deliberately not disposed: writing the styles part is what detects this, and disposing
        // saves, so a using block would raise the same error a second time out of the teardown.
        var document = WDocument.Create();
        var style = document.Styles.Add(WStyleKind.Table, "Branded");

        // A conditional block is CT_TcPrStyleOverride, which has no tcW: a width belongs to the
        // cell using the style, not to the style. Dropping it silently would leave a style that
        // does less than it says, so it is rejected instead.
        style.Conditional(WTableStyleArea.FirstRow).CellFormat.Width = WWidth.Percent(50);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => document.ToArray());
        await Assert.That(exception.Message).Contains("tcW");
    }

    /// <summary>
    /// The schema files don't have w:highlight for any of these, so it was invalid, and couldn't be read back.
    /// </summary>
    [Test]
    public async Task StylesAndNumbersCanBeHighlighted()
    {
        using var document = WDocument.Create();
        document.Styles.Add(WStyleKind.Paragraph, "Marked").Font.Highlight = WHighlightColor.Green;

        var firstRow = document.Styles.Add(WStyleKind.Table, "Branded").Conditional(WTableStyleArea.FirstRow);
        firstRow.Font.Highlight = WHighlightColor.Red;
        firstRow.Font.RightToLeft = true;

        document.Numbering.AddNumbered()[0].Font.Highlight = WHighlightColor.Cyan;

        using var read = WDocumentView.Open(DocumentAssert.IsValid(document));

        await Assert.That(read.Styles["Marked"]!.Value.Font.Highlight).IsEqualTo(WHighlightColor.Green);

        var font = read.Styles["Branded"]!.Value.ConditionalFormats.Single().Font;
        await Assert.That(font.Highlight).IsEqualTo(WHighlightColor.Red);
        await Assert.That(font.RightToLeft.IsOn).IsTrue();

        var level = read.Numbering.Single()[0]!;
        await Assert.That(level.Font.Highlight).IsEqualTo(WHighlightColor.Cyan);
    }

    [Test]
    public async Task ARunOverrideCannotNameAnotherStyle()
    {
        var document = WDocument.Create();
        var style = document.Styles.Add(WStyleKind.Table, "Branded");
        style.Conditional(WTableStyleArea.FirstRow).Font.StyleId = "Emphasis";

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => document.ToArray());
        await Assert.That(exception.Message).Contains("rStyle");
    }

    [Test]
    public async Task AStyleWithConditionalsKeepsItsTablePropertiesFirst()
    {
        using var document = WDocument.Create();
        var style = document.Styles.Add(WStyleKind.Table, "Branded");
        style.Conditional(WTableStyleArea.FirstRow).Font.Bold = true;
        style.TableFormat.Borders.SetAll(WBorderStyle.Single);

        // tblPr precedes tblStylePr in CT_Style's sequence, and the two are written by separate
        // passes, so the order between them is the thing worth pinning.
        var xml = DocumentAssert.PartXml(document, "styles")!;
        await Assert.That(xml.IndexOf("<w:tblPr>", StringComparison.Ordinal)).IsLessThan(xml.IndexOf("<w:tblStylePr", StringComparison.Ordinal));
        DocumentAssert.IsValid(document);
    }
}
