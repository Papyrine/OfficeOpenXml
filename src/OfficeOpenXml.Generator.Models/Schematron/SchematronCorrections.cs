using OfficeOpenXml.Generator.Schematron;

/// <summary>
/// Corrects rules that are wrong in schematrons.json, which is kept the same as upstream's.
/// </summary>
static class SchematronCorrections
{
    const string Metadata = "count(document('Part:/WorkbookPart/CellMetadataPart')//";
    const string Styles = "count(document('Part:/WorkbookPart/WorkbookStylesPart')//";

    // Metadata indexes start at 1, and are for the bk elements in the list. These rules count the lists.
    // Styles of cells are in cellXfs. The named styles are in cellStyle.
    static readonly Dictionary<string, string> _tests = new()
    {
        { $"@x:cm < {Metadata}x:cellMetadata) + 0", $"@x:cm < {Metadata}x:cellMetadata/x:bk) + 1" },
        { $"@x:vm < {Metadata}x:valueMetadata) + 0", $"@x:vm < {Metadata}x:valueMetadata/x:bk) + 1" },
        { $"@x:s < {Styles}x:cellStyle) + 0", $"@x:s < {Styles}x:cellXfs/x:xf) + 0" },
    };

    public static SchematronEntry Apply(SchematronEntry schematron) =>
        _tests.TryGetValue(schematron.Test, out var test)
            ? new()
            {
                Context = schematron.Context,
                Test = test,
                Version = schematron.Version,
                App = schematron.App,
            }
            : schematron;
}
