using OfficeOpenXml.Generator.Models;

/// <summary>
/// Corrects types that are wrong in the schema files, which are kept the same as upstream's.
/// </summary>
/// <remarks>
/// Every correction first checks that the data is still wrong in the way it expects, and throws when it isn't.
/// That fails the build, so a correction gets removed once upstream corrects the data.
/// </remarks>
static class SchemaCorrections
{
    const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    static readonly Dictionary<string, (TypedQName Type, Action<SchemaType> Correct)[]> corrections = new()
    {
        {
            spreadsheet, [("x:CT_Filters/x:filters", MixFiltersAndDates)]
        },
    };

    public static void Apply(SchemaNamespace schema)
    {
        if (schema.TargetNamespace is null ||
            !corrections.TryGetValue(schema.TargetNamespace, out var ofNamespace))
        {
            return;
        }

        foreach (var (name, correct) in ofNamespace)
        {
            var type = schema.Types.FirstOrDefault(_ => name.Equals(_.Name)) ?? throw NoLongerMatches(name);

            correct(type);
        }
    }

    /// <remarks>
    /// The data has a choice of x14:filter*, x:filter* and x:dateGroupItem*, so one list can't have values and dates.
    /// The standard has a sequence of x:filter* and x:dateGroupItem*, and Excel reads and writes both in one list.
    /// As in the data, x14:filter can take the place of x:filter.
    /// </remarks>
    static void MixFiltersAndDates(SchemaType type)
    {
        TypedQName[] expected = ["x14:CT_Filter/x14:filter", "x:CT_Filter/x:filter", "x:CT_DateGroupItem/x:dateGroupItem"];

        var items = type.Particle?.Items.ToList() ?? [];

        if (type.Particle is not {Kind: ParticleType.Choice} ||
            !items.Select(_ => _.Name).SequenceEqual(expected))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                new()
                {
                    Kind = ParticleType.Choice,
                    Occurs =
                    [
                        new()
                        {
                            Max = 1
                        },
                    ],
                    Items = [items[0], items[1]],
                },
                items[2],
            ],
        };
    }

    static InvalidOperationException NoLongerMatches(TypedQName type) =>
        new($"The correction of '{type}' in SchemaCorrections no longer matches the schema files. Remove it if the files were corrected.");
}
