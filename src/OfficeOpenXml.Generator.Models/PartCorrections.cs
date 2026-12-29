using OfficeOpenXml.Generator.Models;

/// <summary>
/// Corrects parts that are wrong in data/parts, which is kept the same as upstream's.
/// </summary>
/// <remarks>
/// As in <see cref="SchemaCorrections"/>, a correction throws when the data isn't wrong in the way it expects.
/// </remarks>
static class PartCorrections
{
    public static void Apply(Part part)
    {
        if (part.Name == "WorkbookPart")
        {
            AddPivotTables(part);
        }
    }

    /// <remarks>
    /// The data only has them in worksheets. A pivot table that isn't on a worksheet, such as the one of a chart directly on the
    /// data model, is in x15:pivotTableReferences of the workbook (MS-XLSX 2.6.87), and Excel 16.0 writes it like that.
    /// </remarks>
    static void AddPivotTables(Part part)
    {
        const string pivotTable = "PivotTablePart";

        if (part.Children.Any(_ => _.Name == pivotTable))
        {
            throw new InvalidOperationException($"The part {part.Name} no longer matches its correction. When the data was corrected, remove the correction from {nameof(PartCorrections)}.");
        }

        part.Children =
        [
            .. part.Children,
            new()
            {
                Name = pivotTable,
                ApiName = "PivotTableParts",
                MaxOccursGreatThanOne = true,
                HasFixedContent = true,
            },
        ];
    }
}
