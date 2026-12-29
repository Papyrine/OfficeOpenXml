using OfficeOpenXml.Generator.Schematron;

/// <summary>
/// Corrects rules that are wrong in schematrons.json, which is kept the same as upstream's.
/// </summary>
/// <remarks>
/// A correction does nothing once upstream corrects or removes its rule. SchematronTests checks that the file still has
/// all of them.
/// </remarks>
static class SchematronCorrections
{
    const string metadata = "count(document('Part:/WorkbookPart/CellMetadataPart')//";
    const string styles = "count(document('Part:/WorkbookPart/WorkbookStylesPart')//";

    // Metadata indexes start at 1, and are for the bk elements in the list. These rules count the lists.
    // Styles of cells are in cellXfs. The named styles are in cellStyle.
    internal static readonly Dictionary<string, string> Tests = new()
    {
        { $"@x:cm < {metadata}x:cellMetadata) + 0", $"@x:cm < {metadata}x:cellMetadata/x:bk) + 1" },
        { $"@x:vm < {metadata}x:valueMetadata) + 0", $"@x:vm < {metadata}x:valueMetadata/x:bk) + 1" },
        { $"@x:s < {styles}x:cellStyle) + 0", $"@x:s < {styles}x:cellXfs/x:xf) + 0" },
    };

    // These are only the name of an attribute, which means that it is required. The standard has all of them as optional.
    // Word reads a margin without w:type as twips, and one without w:w as 0, and it does the same for the other margins,
    // which have no such rule. The rules of w:bottom are for borders too, which don't have these attributes. PowerPoint
    // opens a link without r:id, which these rules call a:id.
    internal static readonly HashSet<(string Context, string Test)> LeftOut =
    [
        ("w:bottom", "@w:type"),
        ("w:bottom", "@w:w"),
        ("a:hlinkClick", "@a:id"),
        ("a:hlinkHover", "@a:id"),
        ("a:hlinkMouseOver", "@a:id"),
    ];

    public static bool IsLeftOut(SchematronEntry schematron) =>
        LeftOut.Contains((schematron.Context.ToString(), schematron.Test));

    public static SchematronEntry Apply(SchematronEntry schematron) =>
        Tests.TryGetValue(schematron.Test, out var test)
            ? new()
            {
                Context = schematron.Context,
                Test = test,
                Version = schematron.Version,
                App = schematron.App,
            }
            : schematron;
}
