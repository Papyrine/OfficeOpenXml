using OfficeOpenXml.Generator.Models;

/// <summary>
/// Corrects types that are wrong in the schema files, and the names of their classes, which are in files of their own.
/// Both are kept the same as upstream's.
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
    const string diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const string model3D = "http://schemas.microsoft.com/office/drawing/2017/model3d";

    static readonly TypedQName protectedRange = "x:CT_ProtectedRange/x:protectedRange";
    static readonly TypedQName securityDescriptor = "xsd:string/x:securityDescriptor";
    static readonly TypedQName diagramExtension = "dgm:CT_DiagramDefinitionExtension/dgm:ext";
    static readonly TypedQName modelExtension = "am3d:CT_Model3DExtension/am3d:ext";

    static readonly Dictionary<TypedQName, TypedQName> renamed = new()
    {
        {
            diagramExtension, "dgm:CT_DiagramDefinitionExtension/a:ext"
        },
        {
            modelExtension, "am3d:CT_Model3DExtension/a:ext"
        },
    };

    static readonly Dictionary<string, (TypedQName Type, Action<SchemaType> Correct)[]> corrections = new()
    {
        {
            spreadsheet,
            [
                ("x:CT_Filters/x:filters", MixFiltersAndDates),
                (protectedRange, GiveProtectedRangesTheirDescriptors),
            ]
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
        {
            diagram,
            [
                (diagramExtension, RenameExtension),
                ("dgm:CT_DiagramDefinitionExtensionList/dgm:extLst", RenameExtensionsInList),
            ]
        },
        {
            model3D,
            [
                (modelExtension, RenameExtension),
                ("am3d:CT_Model3DExtensionList/am3d:extLst", RenameExtensionsInList),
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

        if (schema.TargetNamespace == spreadsheet)
        {
            schema.Types =
            [
                .. schema.Types,
                new()
                {
                    Name = securityDescriptor,
                    Summary = "Security Descriptor.",
                    BaseClass = "OpenXmlLeafTextElement",
                    IsDerived = true,
                    IsLeafText = true,
                },
            ];
        }
    }

    /// <summary>
    /// Gives the types that are renamed or added above their class.
    /// </summary>
    /// <remarks>
    /// A file with the names of classes doesn't say which namespace it is for, so this goes by the types in it. It
    /// doesn't need checks: a type without a class, or with two, fails the build.
    /// </remarks>
    public static StronglyTypedElement[] Apply(StronglyTypedElement[] classes)
    {
        foreach (var element in classes)
        {
            if (renamed.TryGetValue(element.Name, out var name))
            {
                element.Name = name;
            }
        }

        if (!classes.Any(_ => protectedRange.Equals(_.Name)))
        {
            return classes;
        }

        return
        [
            .. classes,
            new()
            {
                Name = securityDescriptor,
                ClassName = "SecurityDescriptor",
            },
        ];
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
    /// The data has a leaf element with the descriptor in an attribute, as in the first edition of the standard. The
    /// later ones have elements too. Excel writes one in a strict workbook, and an attribute in any other. There can be
    /// many elements, but Excel only uses the first (MS-OI29500 2.1.648).
    /// </remarks>
    static void GiveProtectedRangesTheirDescriptors(SchemaType type)
    {
        if (type is not {IsLeafElement: true, BaseClass: "OpenXmlLeafElement", Children: [], Particle: null})
        {
            throw NoLongerMatches(type.Name);
        }

        type.IsLeafElement = false;
        type.BaseClass = "OpenXmlCompositeElement";
        type.Children =
        [
            new()
            {
                Name = securityDescriptor,
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                new()
                {
                    Name = securityDescriptor,
                    Occurs = [new()],
                },
            ],
        };
    }

    /// <remarks>
    /// The items of these lists have the namespace of the list in the data. In the standard, and in MS-ODRAWXML 5.29
    /// for the list of a 3D model, the lists are CT_OfficeArtExtensionList. Its items are a:ext, which Office writes.
    /// </remarks>
    static void RenameExtension(SchemaType type) =>
        type.Name = renamed[type.Name];

    static void RenameExtensionsInList(SchemaType type)
    {
        if (type.Children is not [{PropertyName: null} child] ||
            type.Particle is not {Kind: ParticleType.Sequence, Items: [{Kind: ParticleType.Element} item]} ||
            !child.Name.Equals(item.Name) ||
            !renamed.TryGetValue(child.Name, out var name))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children =
        [
            new()
            {
                Name = name
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                new()
                {
                    Name = name,
                    Occurs = item.Occurs,
                    InitialVersion = item.InitialVersion,
                },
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
