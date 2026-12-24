using OfficeOpenXml.Generator.Schematron;

/// <summary>
/// Corrects rules that are wrong in schematrons.json, which is kept the same as upstream's.
/// </summary>
static class SchematronCorrections
{
    const string metadata = "count(document('Part:/WorkbookPart/CellMetadataPart')//";
    const string styles = "count(document('Part:/WorkbookPart/WorkbookStylesPart')//";

    // Metadata indexes start at 1, and are for the bk elements in the list. These rules count the lists.
    // Styles of cells are in cellXfs. The named styles are in cellStyle.
    static readonly Dictionary<string, string> tests = new()
    {
        { $"@x:cm < {metadata}x:cellMetadata) + 0", $"@x:cm < {metadata}x:cellMetadata/x:bk) + 1" },
        { $"@x:vm < {metadata}x:valueMetadata) + 0", $"@x:vm < {metadata}x:valueMetadata/x:bk) + 1" },
        { $"@x:s < {styles}x:cellStyle) + 0", $"@x:s < {styles}x:cellXfs/x:xf) + 0" },
    };

    public static SchematronEntry Apply(SchematronEntry schematron) =>
        tests.TryGetValue(schematron.Test, out var test)
            ? new()
            {
                Context = schematron.Context,
                Test = test,
                Version = schematron.Version,
                App = schematron.App,
            }
            : schematron;
}
