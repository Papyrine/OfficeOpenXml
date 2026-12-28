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
    const string drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
    const string math = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    static readonly Dictionary<string, (TypedQName Type, Action<SchemaType> Correct)[]> corrections = new()
    {
        {
            spreadsheet, [("x:CT_Filters/x:filters", MixFiltersAndDates)]
        },
        {
            drawing2010, [("a14:CT_TextMath/a14:m", GiveMathItsContent)]
        },
        {
            math,
            [
                ("m:CT_R/m:r", FormatMathRunsInDrawings),
                ("m:CT_CtrlPr/m:ctrlPr", FormatMathControlsInDrawings),
            ]
        },
    };

    public static void Apply(SchemaNamespace schema)
    {
        if (!corrections.TryGetValue(schema.TargetNamespace, out var ofNamespace))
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

        var items = type.Particle?.Items ?? [];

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

    /// <remarks>
    /// The data has a leaf element, so an equation couldn't be read, and was lost when it was cloned.
    /// It has one child: m:oMath or m:oMathPara in a paragraph, and m:mathPr in the properties of a presentation.
    /// The schema in MS-ODRAWXML 2.3.3.41 only has the first, but its text (2.2.5) and PowerPoint have all three.
    /// </remarks>
    static void GiveMathItsContent(SchemaType type)
    {
        if (type is not {IsLeafElement: true, BaseClass: "OpenXmlLeafElement", Children: [], Particle: null})
        {
            throw NoLongerMatches(type.Name);
        }

        type.IsLeafElement = false;
        type.BaseClass = "OpenXmlCompositeElement";
        type.CompositeType = ParticleOrderType.OneChoice;
        type.Children =
        [
            new()
            {
                Name = "m:CT_OMathPara/m:oMathPara",
                PropertyName = "MathParagraph",
            },
            new()
            {
                Name = "m:CT_OMath/m:oMath",
                PropertyName = "OfficeMath",
            },
            new()
            {
                Name = "m:CT_MathPr/m:mathPr",
                PropertyName = "MathProperties",
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Choice,
            Items =
            [
                .. type.Children.Select(_ => new Particle
                {
                    Name = _.Name
                }),
            ],
        };
    }

    /// <remarks>
    /// In an equation, the data only has w:rPr for the format of the text, as Word writes it. PowerPoint
    /// writes a:rPr there. MS-ODRAWXML 2.2.5 allows it in a run, and doesn't allow the elements of Word.
    /// </remarks>
    static void FormatMathRunsInDrawings(SchemaType type)
    {
        if (type.Particle is not {Kind: ParticleType.Sequence, Items: [var mathFormat, {Kind: ParticleType.Group}, var content]} ||
            !OnlyHasFormatOfWord(type))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children =
        [
            .. type.Children,
            new()
            {
                Name = drawingFormat.Name!,
                PropertyName = "DrawingRunProperties",
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                mathFormat,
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
                    Items = [wordFormat, drawingFormat],
                },
                content,
            ],
        };
    }

    /// <remarks>
    /// The format of what isn't a run, such as the line of a fraction. As for a run, PowerPoint writes a:rPr.
    /// </remarks>
    static void FormatMathControlsInDrawings(SchemaType type)
    {
        if (type.Particle is not {Kind: ParticleType.Sequence, Items: [{Kind: ParticleType.Group, Items: [{Kind: ParticleType.Choice} choice]} group]} ||
            !OnlyHasFormatOfWord(type))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children =
        [
            .. type.Children,
            new()
            {
                Name = drawingFormat.Name!,
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                new()
                {
                    Kind = ParticleType.Group,
                    Occurs = group.Occurs,
                    Items =
                    [
                        new()
                        {
                            Kind = ParticleType.Choice,
                            Occurs = choice.Occurs,
                            Items = [.. choice.Items, drawingFormat],
                        },
                    ],
                },
            ],
        };
    }

    static readonly Particle wordFormat = new()
    {
        Name = "w:CT_RPr/w:rPr"
    };

    static readonly Particle drawingFormat = new()
    {
        Name = "a:CT_TextCharacterProperties/a:rPr",
        InitialVersion = OfficeVersion.Office2010,
    };

    static bool OnlyHasFormatOfWord(SchemaType type)
    {
        var names = type.Elements.Select(_ => _.Name).ToList();

        return names.Contains(wordFormat.Name) && !names.Contains(drawingFormat.Name);
    }

    static InvalidOperationException NoLongerMatches(TypedQName type) =>
        new($"The correction of '{type}' in SchemaCorrections no longer matches the schema files. Remove it if the files were corrected.");
}
