using OfficeOpenXml.Generator.Models;

/// <summary>
/// Corrects types that are wrong in the schema files, and the names of their classes, which are in files of their own.
/// Both are kept the same as upstream's.
/// </summary>
/// <remarks>
/// Every correction first checks that the data is still wrong in the way it expects, and throws when it isn't.
/// That fails the build, so a correction gets removed once upstream corrects the data.
/// <para>
/// The types of a namespace that the schema files don't have are in data-additions/. Their parents are corrected here.
/// </para>
/// </remarks>
static class SchemaCorrections
{
    const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
    const string math = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    const string diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const string model3D = "http://schemas.microsoft.com/office/drawing/2017/model3d";
    const string drawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const string chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    const string chart2017 = "http://schemas.microsoft.com/office/drawing/2017/03/chart";
    const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string presentation2013 = "http://schemas.microsoft.com/office/powerpoint/2012/main";

    static readonly TypedQName protectedRange = "x:CT_ProtectedRange/x:protectedRange";
    static readonly TypedQName securityDescriptor = "xsd:string/x:securityDescriptor";
    static readonly TypedQName diagramExtension = "dgm:CT_DiagramDefinitionExtension/dgm:ext";
    static readonly TypedQName modelExtension = "am3d:CT_Model3DExtension/am3d:ext";
    static readonly TypedQName wrongChartExtension = "c16r3:CT_DataDisplayOptions16/c:ext";
    static readonly TypedQName chartExtension = "c:CT_ChartExtension/c:ext";
    static readonly TypedQName listRunProperties = "w:CT_RPrList/w:rPr";
    static readonly TypedQName presetTransition = "p15:CT_PresetTransition/p15:prstTrans";
    static readonly TypedQName isNarration = "p15:CT_IsNarration/p15:isNarration";
    static readonly TypedQName placeholderExtension = "p:CT_PlaceholderExtension/p:ext";
    static readonly TypedQName placeholderType = "p232:CT_PlaceholderTypeExtension/p232:phTypeExt";

    // The same as the values of paragraphs
    static readonly SchemaEnumFacet[] startAndEnd =
    [
        new()
        {
            Value = "start",
            Version = OfficeVersion.Office2010,
        },
        new()
        {
            Value = "end",
            Version = OfficeVersion.Office2010,
        },
    ];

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
                ("x:CT_Workbook/x:workbook", AddRevisionToWorkbooks),
                ("x:CT_WorkbookExtension/x:ext", AddExtensionsOfWorkbooks),
                ("x:CT_PivotCacheDefinitionExtension/x:ext", AddCleanDataSourcesToExtensions),
                ("x:CT_pivotTableDefinitionExtension/x:ext", AddElementsToExtensionsOfPivotTables),
                ("x:CT_Extension/x:ext", AddElementsToExtensions),
            ]
        },
        {
            drawingMain,
            [
                ("a:CT_GraphicalObjectData/a:graphicData", AddKnownElementsToGraphics),
                ("a:CT_OfficeArtExtension/a:ext", AddElementsToExtensionsOfDrawings),
            ]
        },
        {
            word,
            [
                ("w:CT_RPrBaseStyleable/w:rPr", AddMissingRunProperties),
                ("w:CT_RPrStyle/w:rPr", AddMissingRunProperties),
                (listRunProperties, AddMissingRunProperties),
                ("w:CT_PPr/w:pPr", AddCollapsed),
                ("w:CT_PPrBase/w:pPr", AddCollapsed),
                ("w:CT_PPrBaseStyleable/w:pPr", AddCollapsed),
                ("w:CT_PPrExtended/w:pPr", AddCollapsed),
                ("w:CT_PPrStyle/w:pPr", AddCollapsed),
                ("w:CT_TblWidth/", AllowUnitsInWidths),
            ]
        },
        {
            presentation,
            [
                ("p:CT_SlideTransition/p:transition", AddMorphToTransitions),
                ("p:CT_ApplicationNonVisualDrawingPropsExtension/p:ext", AddElementsToExtensionsOfShapes),
                ("p:CT_PresentationPropertiesExtension/p:ext", AddReadOnlyToExtensions),
                ("p:CT_Extension/p:ext", AddElementsToExtensionsOfPresentations),
                ("p188:CT_CommentPropertiesExtension/p:ext", AllowAnyExtensionOfComments),
            ]
        },
        {
            drawing2010, [("a14:CT_TextMath/a14:m", GiveMathItsContent)]
        },
        {
            chart,
            [
                ("c:CT_LineSer/c:ser", RemovePictureOptions),
                ("c:CT_PieSer/c:ser", RemovePictureOptions),
                ("c:CT_RadarSer/c:ser", RemovePictureOptions),
                ("c:CT_BubbleSer/c:ser", RemovePictureOptions),
                ("c:CT_SurfaceSer/c:ser", RemovePictureOptionsAndBubbles),
            ]
        },
        {
            chart2012,
            [
                ("c:CT_LineSer/c15:ser", RemovePictureOptions),
                ("c:CT_PieSer/c15:ser", RemovePictureOptions),
                ("c:CT_RadarSer/c15:ser", RemovePictureOptions),
                ("c:CT_BubbleSer/c15:ser", RemovePictureOptions),
                ("c:CT_SurfaceSer/c15:ser", RemovePictureOptionsAndBubbles),
            ]
        },
        {
            chart2017, [("c16r3:CT_BooleanFalse/c16r3:dispNaAsBlank", RemovePrefixOfValue)]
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

    /// <summary>
    /// The enums that are missing values, with the values that the data has for them.
    /// </summary>
    /// <remarks>
    /// The standard has one type for the alignment of paragraphs, tables and the numbers of lists, with start and end. The
    /// data has a type for each, and only the one of paragraphs has these two. Word 16.0 writes them in strict documents,
    /// and reads them in any other as left and right.
    /// <para>
    /// The anchor of text in a shape or a cell of a table can also be just and dist. PowerPoint 16.0 reads and writes both.
    /// </para>
    /// <para>
    /// The others are in the standard, and Office 16.0 keeps them when it opens and saves a file, where it drops or refuses
    /// a made-up value. Microsoft's notes about the standard list most of them as not supported, so they are in few files.
    /// The other values of the standard that aren't in the data are left out, because Office ignores them or refuses the file.
    /// </para>
    /// </remarks>
    static readonly Dictionary<string, (QName Type, string[] Values, SchemaEnumFacet[] Missing)[]> missingValues = new()
    {
        {
            word,
            [
                ("w:ST_LevelJustification", ["left", "center", "right"], startAndEnd),
                ("w:ST_TblJc", ["left", "center", "right"], startAndEnd),
                (
                    "w:ST_VerticalTblJc",
                    ["top", "center", "bottom"],
                    [
                        new()
                        {
                            Value = "both",
                            Comments = "Vertical Justification. Word shows the text at the top",
                        },
                    ]),
                (
                    "w:ST_FtnPos",
                    ["pageBottom", "beneathText", "sectEnd"],
                    [
                        new()
                        {
                            Value = "docEnd",
                            Name = "DocumentEnd",
                            Comments = "Footnotes Positioned at End of Document. Word shows them beneath the text",
                        },
                    ]),
                (
                    "w:ST_CaptionPos",
                    ["above", "below"],
                    [
                        new()
                        {
                            Value = "left",
                            Comments = "Position Caption to the Left of Object",
                        },
                        new()
                        {
                            Value = "right",
                            Comments = "Position Caption to the Right of Object",
                        },
                    ]),
            ]
        },
        {
            spreadsheet,
            [
                (
                    "x:ST_FormatAction",
                    ["blank", "formatting"],
                    [
                        new()
                        {
                            Value = "drill",
                        },
                        new()
                        {
                            Value = "formula",
                        },
                    ]),
            ]
        },
        {
            presentation,
            [
                (
                    "p:ST_TLTimeNodeMasterRelation",
                    ["sameClick", "nextClick"],
                    [
                        new()
                        {
                            Value = "lastClick",
                        },
                    ]),
            ]
        },
        {
            drawingMain,
            [
                (
                    "a:ST_TextAnchoringType",
                    ["t", "ctr", "b"],
                    [
                        new()
                        {
                            Value = "just",
                            Name = "Justified",
                        },
                        new()
                        {
                            Value = "dist",
                            Name = "Distributed",
                        },
                    ]),
            ]
        },
    };

    /// <summary>
    /// The attributes that are a whole number of twips in the data, and that the standard also allows a unit for. Its types
    /// for them are ST_TwipsMeasure, ST_SignedTwipsMeasure and ST_MeasurementOrPercent.
    /// </summary>
    /// <remarks>
    /// These are all of them. The data has the other attributes with these types as strings, with a pattern for the unit.
    /// <see cref="AllowUnitsInWidths"/> adds the one that is missing.
    /// Word 16.0 reads a unit in each, and writes one in strict documents, except in w:tblpPr and w:trHeight. In the
    /// standard, m:lMargin and the other lengths of equations can have a unit too, but Word doesn't read it.
    /// </remarks>
    static readonly (TypedQName Type, QName[] Attributes)[] lengths =
    [
        ("w:CT_FramePr/w:framePr", ["w:h"]),
        ("w:CT_TabStop/w:tab", ["w:pos"]),
        ("w:CT_FitText/w:fitText", ["w:val"]),
        ("w:CT_TblWidthDxaNil/", ["w:w"]),
        ("w:CT_TblWidthShort/w:tblInd", ["w:w"]),
        ("w:CT_TblPPr/w:tblpPr", ["w:leftFromText", "w:rightFromText", "w:topFromText", "w:bottomFromText", "w:tblpX", "w:tblpY"]),
        ("w:CT_Height/w:trHeight", ["w:val"]),
        ("w:CT_PageSz/w:pgSz", ["w:w", "w:h"]),
        ("w:CT_PageMar/w:pgMar", ["w:top", "w:right", "w:bottom", "w:left", "w:header", "w:footer", "w:gutter"]),

        // The attribute is in the base type, which w:bookFoldPrintingSheets has too. That is a number of pages.
        ("w:CT_NonNegativeShort/w:defaultTabStop", ["w:val"]),
    ];

    public static void Apply(SchemaNamespace schema)
    {
        AddMissingValues(schema);
        SmartTags.AddTo(schema);

        if (schema.TargetNamespace == word)
        {
            MarkLengths(schema);
        }

        if (schema.TargetNamespace == presentation)
        {
            RemoveExtensionOfPlaceholders(schema);
        }

        if (schema.TargetNamespace == presentation2013)
        {
            schema.Types = [.. schema.Types, CreateNarration(schema)];
        }

        if (schema.TargetNamespace == chart)
        {
            ReplaceExtensionOfCharts(schema);
        }

        PivotCharts.Correct(schema);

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

    static void MarkLengths(SchemaNamespace schema)
    {
        foreach (var (name, names) in lengths)
        {
            var type = Find(name);

            // The type of an element can have its attributes in an abstract type without a name
            var attributes = type.Attributes.Count == 0 && type.IsDerived
                ? Find(new(name.Type, QName.Parse(""))).Attributes
                : type.Attributes;

            if (names.Any(length => attributes.FirstOrDefault(_ => length.Equals(_.QName)) is not {Type: "Int16Value" or "Int32Value" or "UInt32Value"}))
            {
                throw NoLongerMatches(name);
            }

            type.Lengths = names;
        }

        SchemaType Find(TypedQName name) =>
            schema.Types.FirstOrDefault(_ => name.Equals(_.Name)) ?? throw NoLongerMatches(name);
    }

    static void AddMissingValues(SchemaNamespace schema)
    {
        if (!missingValues.TryGetValue(schema.TargetNamespace, out var ofNamespace))
        {
            return;
        }

        foreach (var (name, values, missing) in ofNamespace)
        {
            if (schema.Enums.FirstOrDefault(_ => name.Equals(_.Type)) is not { } found ||
                !found.Facets.Select(_ => _.Value).SequenceEqual(values))
            {
                throw NoLongerMatches(name);
            }

            found.Facets = [.. found.Facets, .. missing];
        }
    }

    /// <summary>
    /// Gives the types that are renamed or added above their class, and leaves out the class of the one that is removed.
    /// </summary>
    /// <remarks>
    /// A file with the names of classes doesn't say which namespace it is for, so this goes by the types in it. It
    /// doesn't need checks: a type without a class, or with two, fails the build.
    /// </remarks>
    public static StronglyTypedElement[] Apply(StronglyTypedElement[] classes)
    {
        classes = [.. classes.Where(_ => !placeholderExtension.Equals(_.Name))];

        foreach (var element in classes)
        {
            if (renamed.TryGetValue(element.Name, out var name))
            {
                element.Name = name;
            }
            else if (wrongChartExtension.Equals(element.Name))
            {
                element.Name = chartExtension;
                element.ClassName = "ChartExtension";
            }
        }

        if (classes.Any(_ => protectedRange.Equals(_.Name)))
        {
            return [.. classes, Class(securityDescriptor, "SecurityDescriptor")];
        }

        if (classes.Any(_ => presetTransition.Equals(_.Name)))
        {
            return [.. classes, Class(isNarration, "IsNarration")];
        }

        return [.. classes, .. SmartTags.ClassesFor(classes), .. PivotCharts.ClassesFor(classes)];
    }

    public static StronglyTypedElement Class(TypedQName name, string className) =>
        new()
        {
            Name = name,
            ClassName = className,
        };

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
    /// The data has the type of xr:revisionPtr, but no parent for it. Excel writes it after x15ac:absPath. It doesn't get a
    /// property, because it is only for Excel: others must ignore it (MS-XLSX 2.4.72).
    /// </remarks>
    static void AddRevisionToWorkbooks(SchemaType type)
    {
        TypedQName revision = "xr:CT_RevisionPtr/xr:revisionPtr";
        TypedQName path = "x15ac:CT_AbsolutePath/x15ac:absPath";

        if (type.Particle is not {Kind: ParticleType.Sequence} particle ||
            particle.Items.Any(_ => revision.Equals(_.Name)) ||
            !particle.Items.Any(_ => path.Equals(_.Name)))
        {
            throw NoLongerMatches(type.Name);
        }

        InsertChildren(
            type,
            path,
            new SchemaElement
            {
                Name = revision,
            });
        particle.Items =
        [
            .. particle.Items.SelectMany<Particle, Particle>(_ => path.Equals(_.Name)
                ? [_, Optional(revision, OfficeVersion.Office2016)]
                : [_]),
        ];
    }

    /// <remarks>
    /// The data has the types of the other extensions of a workbook, but not these two. MS-XLSX 2.2.4.11 lists them.
    /// </remarks>
    static void AddExtensionsOfWorkbooks(SchemaType type) =>
        AddToChoice(
            type,
            ("xcalcf:CT_CalcFeatures/xcalcf:calcFeatures", "CalcFeatures", OfficeVersion.Office2019),
            ("xxlnp:CT_ExternalLinksPr/xxlnp:externalLinksPr", "ExternalLinksPr", OfficeVersion.Office2021));

    /// <remarks>
    /// Excel 16.0 writes this for every pivot table. The type is in data-additions/.
    /// </remarks>
    static void AddCleanDataSourcesToExtensions(SchemaType type) =>
        AddToChoice(type, ("xsd:boolean/xlpdsc:dataSourceClean", "DataSourceClean", OfficeVersion.Microsoft365));

    /// <remarks>
    /// The data has the types, but not that they are in this extension (MS-XLSX 2.2.4.5). Excel 16.0 writes the formats for a
    /// chart directly on the data model, when a measure has one, and the other element for every pivot table.
    /// </remarks>
    static void AddElementsToExtensionsOfPivotTables(SchemaType type) =>
        AddToChoice(
            type,
            ("x15:CT_PivotTableServerFormats/x15:pivotTableServerFormats", "PivotTableServerFormats", OfficeVersion.Office2013),
            ("xpdl:CT_PivotTableDefinition16/xpdl:pivotTableDefinition16", "PivotTableDefinition16", OfficeVersion.Office2019));

    /// <remarks>
    /// These are in p:nvPr. PowerPoint marks what it records for the narration of a slide with the first (MS-PPTX 2.2.14). The
    /// data has neither that element nor its type. It has the types of the others, without a parent (2.2.17 to 2.2.19): what
    /// the designer of PowerPoint added, and the headers, footers and watermarks for the classification of a document.
    /// PowerPoint 16.0 reads and writes them, and refuses a file where they have a value that isn't valid.
    /// </remarks>
    static void AddElementsToExtensionsOfShapes(SchemaType type) =>
        AddToChoice(
            type,
            (isNarration, "IsNarration", OfficeVersion.Office2013),
            ("p16:CT_DesignElement/p16:designElem", "DesignElement", OfficeVersion.Office2016),
            ("p184:CT_ClassificationOutcome/p184:classification", "ClassificationOutcome", OfficeVersion.Office2019),
            ("p202:CT_DesignerDrawingProps/p202:designPr", "DesignerDrawingProps", OfficeVersion.Office2021));

    /// <remarks>
    /// The data has the type, but not that it is in this extension (MS-PPTX 2.2.16). With it, PowerPoint 16.0 recommends to open
    /// the presentation as read-only.
    /// </remarks>
    static void AddReadOnlyToExtensions(SchemaType type) =>
        AddToChoice(type, ("p1710:CT_ReadonlyRecommended/p1710:readonlyRecommended", "ReadonlyRecommended", OfficeVersion.Office2019));

    static SchemaType CreateNarration(SchemaNamespace schema)
    {
        if (schema.Types.Any(_ => isNarration.Equals(_.Name)))
        {
            throw NoLongerMatches(isNarration);
        }

        return new()
        {
            Name = isNarration,
            Summary = "Whether the shape is a narration.",
            BaseClass = "OpenXmlLeafElement",
            IsLeafElement = true,
            Version = OfficeVersion.Office2013,
            Attributes =
            [
                new()
                {
                    QName = QName.Parse(":val"),
                    PropertyName = "Val",
                    Type = "BooleanValue",
                    PropertyComments = "Whether the shape is a narration, false by default",
                    Version = OfficeVersion.Office2013,
                },
            ],
        };
    }

    /// <remarks>
    /// For an extension that has a type of its own: a choice of the elements that the data has for it, and any other.
    /// </remarks>
    static void AddToChoice(SchemaType type, params (TypedQName Name, string Property, OfficeVersion Version)[] elements)
    {
        if (type.Particle is not {Kind: ParticleType.Choice, Items: [.., {Kind: ParticleType.Any} any]} particle ||
            particle.Items.Any(item => elements.Any(_ => _.Name.Equals(item.Name))))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children = [.. type.Children, .. elements.Select(_ => Element(_.Name, _.Property))];
        particle.Items =
        [
            .. particle.Items.Take(particle.Items.Count - 1),
            .. elements.Select(_ => new Particle
            {
                Name = _.Name,
                InitialVersion = _.Version,
            }),
            any,
        ];
    }

    /// <remarks>
    /// Any element can be in this x:ext, and the types that Microsoft extended have one of their own in the data. That is
    /// missing for x:filterColumn and x:sortState, although the data has the elements that are in it (MS-XLSX 2.2.4.12). Excel
    /// writes a filter with values and dates like that. The dynamic arrays are in x:bk of x:futureMetadata, and Excel writes one
    /// when a formula is spilled. The icons are in x:sheetView and x:customSheetView, and their types are in data-additions/.
    /// The last is in x15:dataModel (MS-XLSX 2.2.4.11), and Excel writes it when the dates of a data model are grouped.
    /// </remarks>
    static void AddElementsToExtensions(SchemaType type) =>
        AddToExtensions(
            type,
            "xlrd2:CT_RichFilterColumn/xlrd2:filterColumn",
            "xlrd2:CT_RichSortCondition/xlrd2:richSortCondition",
            "xda:CT_DynamicArrayProperties/xda:dynamicArrayProperties",
            "xlsdti:CT_ShowDataTypeIcons/xlsdti:showDataTypeIcons",
            "xlsdti:CT_ShowDataTypeIcons/xlsdti:showDataTypeIconsCustomSheetView",
            "x16:CT_ModelTimeGroupings/x16:modelTimeGroupings");

    /// <remarks>
    /// The same for a:ext. The first is in the shapes of SmartArt layouts (MS-ODRAWXML 2.32.1.2). 16 of the 176 layouts of
    /// Excel 16.0 have it. PowerPoint writes the other two for every row and column of a table. The data has all three
    /// elements, and the last two in a:graphicData, where they aren't used.
    /// </remarks>
    static void AddElementsToExtensionsOfDrawings(SchemaType type) =>
        AddToExtensions(
            type,
            "a:CT_ShapeProperties/dgm1612:spPr",
            "a16:CT_Identifier/a16:rowId",
            "a16:CT_Identifier/a16:colId");

    /// <remarks>
    /// The same for p:ext. PowerPoint 16.0 writes the first in the placeholder of a Cameo, its name for the picture of a camera.
    /// The other is in p14:media, and has the captions of a video or a sound (MS-PPTX 2.2.4.1).
    /// </remarks>
    static void AddElementsToExtensionsOfPresentations(SchemaType type) =>
        AddToExtensions(
            type,
            placeholderType,
            "p173:CT_TracksInfo/p173:tracksInfo");

    /// <remarks>
    /// The data has a type for the extension above, without a uri. No element has a child of that type, so nothing was read as
    /// its class, and validation reported it wherever it was added.
    /// </remarks>
    static void RemoveExtensionOfPlaceholders(SchemaNamespace schema)
    {
        var wrong = schema.Types.FirstOrDefault(_ => placeholderExtension.Equals(_.Name));

        if (wrong is not {Attributes: [], Children: [{ } child]} ||
            !placeholderType.Equals(child.Name) ||
            schema.Types.Any(type => type.Children.Any(_ => placeholderExtension.Equals(_.Name))))
        {
            throw NoLongerMatches(placeholderExtension);
        }

        schema.Types = [.. schema.Types.Where(_ => _ != wrong)];
    }

    /// <remarks>
    /// The data only has the two elements in the extension of a comment, and no uri. In MS-PPTX 2.16.3.3 it is a p:ext as any
    /// other, which requires the uri and can have any element. PowerPoint 16.0 writes the uri, and keeps the extensions that it
    /// doesn't know. The properties for the two elements stay.
    /// </remarks>
    static void AllowAnyExtensionOfComments(SchemaType type)
    {
        if (type is not
            {
                Attributes: [],
                CompositeType: ParticleOrderType.OneSequence,
                Particle: {Kind: ParticleType.Sequence, Items: [{Name: { } tasks} first, {Name: { } reactions} second]}
            })
        {
            throw NoLongerMatches(type.Name);
        }

        type.CompositeType = ParticleOrderType.OneChoice;
        type.Attributes =
        [
            new()
            {
                QName = QName.Parse(":uri"),
                Type = "StringValue",
                PropertyComments = "URI",
                Validators =
                [
                    new()
                    {
                        Name = "RequiredValidator"
                    },
                    new()
                    {
                        Name = "StringValidator",
                        Arguments =
                        [
                            new()
                            {
                                Name = "IsToken",
                                Type = ArgumentType.Boolean,
                                Value = "True",
                            },
                        ],
                        IsInitialVersion = true,
                    },
                ],
            },
        ];
        type.Particle = new()
        {
            Kind = ParticleType.Choice,
            Items =
            [
                new()
                {
                    Name = tasks,
                    InitialVersion = first.InitialVersion,
                },
                new()
                {
                    Name = reactions,
                    InitialVersion = second.InitialVersion,
                },
                new()
                {
                    Kind = ParticleType.Any,
                    Occurs =
                    [
                        new()
                        {
                            Max = 1
                        },
                    ],
                },
            ],
        };
    }

    static void AddToExtensions(SchemaType type, params TypedQName[] elements)
    {
        if (type is not {Children: [], AdditionalElements: [], Particle.Items: [{Kind: ParticleType.Any}]})
        {
            throw NoLongerMatches(type.Name);
        }

        AddKnownElements(type, elements);
    }

    /// <remarks>
    /// For a type that can have any element, so its particle doesn't change. They don't get properties.
    /// </remarks>
    static void AddKnownElements(SchemaType type, params TypedQName[] elements)
    {
        type.AdditionalElements = [.. type.AdditionalElements, .. elements];
        type.Children =
        [
            .. type.Children,
            .. elements.Select(_ => new SchemaElement
            {
                Name = _
            }),
        ];
    }

    /// <remarks>
    /// Any element can be in a:graphicData, so the data has a list of those that are read as their class. The charts that
    /// Office 2016 added and 3D models aren't in it, although it has the older charts, c:chart. The zooms of PowerPoint are
    /// in data-additions/. MS-PPTX 2.2.15 has them in p:spTree, but PowerPoint writes them here.
    /// </remarks>
    static void AddKnownElementsToGraphics(SchemaType type)
    {
        TypedQName[] missing =
        [
            "cx:CT_RelId/cx:chart",
            "am3d:CT_Model3D/am3d:model3d",
            "psez:CT_SectionZoom/psez:sectionZm",
            "pslz:CT_SlideZoom/pslz:sldZm",
            "psuz:CT_SummaryZoom/psuz:summaryZm",
        ];

        if (type.AdditionalElements.Count == 0 ||
            type.AdditionalElements.Intersect(missing).Any())
        {
            throw NoLongerMatches(type.Name);
        }

        AddKnownElements(type, missing);
    }

    /// <remarks>
    /// The data has the transitions that PowerPoint 2010 and 2013 added. The one after those is Morph (MS-PPTX 2.2.1).
    /// </remarks>
    static void AddMorphToTransitions(SchemaType type)
    {
        TypedQName morph = "p159:CT_MorphTransition/p159:morph";

        if (type.Particle is not {Kind: ParticleType.Sequence, Items: [{Kind: ParticleType.Choice, Items: [.., {Name: { } last}]} transitions, ..]} ||
            !presetTransition.Equals(last))
        {
            throw NoLongerMatches(type.Name);
        }

        InsertChildren(
            type,
            presetTransition,
            new SchemaElement
            {
                Name = morph,
            });
        transitions.Items =
        [
            .. transitions.Items,
            new()
            {
                Name = morph,
                InitialVersion = OfficeVersion.Office2019,
            },
        ];
    }

    /// <remarks>
    /// The data has fewer elements for the w:rPr of the defaults and the conditions of table styles, of a style and of the
    /// number of a list than for that of a run. The names of the properties are the same as for a run.
    /// <para>
    /// In the standard they are all the same type, but MS-OI29500 2.1.245, 2.1.248 and 2.1.260 say that Word doesn't allow
    /// w:highlight, w:rtl and w:cs in them, and 2.1.291 says it of w:highlight for the number of a list. Word 16.0 does: it
    /// reads them, applies the highlight and writes all three. It doesn't write w:rStyle there, so that is still missing.
    /// </para>
    /// <para>
    /// Word 2010 added the effects and typography to every w:rPr (MS-DOCX 2.2.1), and Word writes them in all of them.
    /// </para>
    /// </remarks>
    static void AddMissingRunProperties(SchemaType type)
    {
        if (type.Particle is not { } particle ||
            type.Elements.Any(_ => _.Name!.QName.Prefix == "w14") ||
            FindGroups(particle) is not { } groups)
        {
            throw NoLongerMatches(type.Name);
        }

        Insert("w:CT_HpsMeasure/w:szCs", highlight);

        // The data has them for the number of a list
        if (!listRunProperties.Equals(type.Name))
        {
            Insert("w:CT_VerticalAlignRun/w:vertAlign", direction);
        }

        InsertChildren(type, lastRunProperty, [.. textEffects, .. typography]);
        groups.Items = [.. groups.Items, EffectGroup(textEffects), EffectGroup(typography)];

        // The groups of elements are in groups themselves
        static Particle? FindGroups(Particle particle) =>
            particle.Items is [.., { } group] &&
            EndsWith(group, lastRunProperty)
                ? particle
                : particle.Items.Select(FindGroups).FirstOrDefault(_ => _ is not null);

        static bool EndsWith(Particle group, TypedQName name) =>
            group is {Kind: ParticleType.Group, Items: [{Items: [.., {Name: { } last}]}]} &&
            last.Equals(name);

        void Insert(TypedQName previous, SchemaElement[] elements)
        {
            if (elements.Any(added => type.Elements.Any(_ => added.Name.Equals(_.Name))) ||
                !groups.Items.Any(_ => EndsWith(_, previous)))
            {
                throw NoLongerMatches(type.Name);
            }

            InsertChildren(type, previous, elements);
            groups.Items =
            [
                .. groups.Items.SelectMany<Particle, Particle>(_ => EndsWith(_, previous)
                    ? [_, OptionalGroup(elements)]
                    : [_]),
            ];
        }

        // As the groups of the data
        static Particle OptionalGroup(SchemaElement[] elements) =>
            new()
            {
                Kind = ParticleType.Group,
                Occurs =
                [
                    new()
                    {
                        Max = 1
                    },
                ],
                Items = [SequenceOf(elements, OfficeVersion.Office2007)],
            };

        static Particle EffectGroup(SchemaElement[] elements) =>
            new()
            {
                Kind = ParticleType.Group,
                InitialVersion = OfficeVersion.Office2010,
                Items = [SequenceOf(elements, OfficeVersion.Office2010)],
            };

        static Particle SequenceOf(SchemaElement[] elements, OfficeVersion version) =>
            new()
            {
                Kind = ParticleType.Sequence,
                Items = [.. elements.Select(_ => Optional(_.Name, version))],
            };
    }

    /// <remarks>
    /// A heading that is collapsed when the document is opened. The data has the class, but only in a:graphicData, where it
    /// isn't used. Word 16.0 reads and writes it in every w:pPr: those of a paragraph and its earlier version, a style, a
    /// condition of a table style, the level of a list and the defaults. It writes it after w:divId and before w:cnfStyle.
    /// </remarks>
    static void AddCollapsed(SchemaType type)
    {
        TypedQName collapsed = "w:CT_OnOff/w15:collapsed";
        TypedQName division = "w:CT_NonZeroDecimalNumber/w:divId";

        // Only the w:pPr of a paragraph and of its earlier version have w:divId
        var previous = type.Elements.Any(_ => division.Equals(_.Name)) ? division : "w:CT_DecimalNumber/w:outlineLvl";

        if (type.Elements.Any(_ => collapsed.Equals(_.Name)) ||
            type.Particle is not { } particle ||
            FindParent(particle, previous) is not {Kind: ParticleType.Sequence} parent)
        {
            throw NoLongerMatches(type.Name);
        }

        InsertChildren(type, previous, Element(collapsed, "DefaultCollapsed"));
        parent.Items =
        [
            .. parent.Items.SelectMany<Particle, Particle>(_ => previous.Equals(_.Name)
                ? [_, Optional(collapsed, OfficeVersion.Office2013)]
                : [_]),
        ];

        static Particle? FindParent(Particle particle, TypedQName name) =>
            particle.Items.Any(_ => name.Equals(_.Name))
                ? particle
                : particle.Items.Select(_ => FindParent(_, name)).FirstOrDefault(_ => _ is not null);
    }

    /// <remarks>
    /// The width of a table or a cell, a margin of one, or the space between cells. Its type in the standard is
    /// ST_MeasurementOrPercent, so it can have a unit too, and Word writes one in strict documents. The data only has a number
    /// or a percentage, in one union for Office 2010 and another for the later versions.
    /// </remarks>
    static void AllowUnitsInWidths(SchemaType type)
    {
        if (type.Attributes is not [{QName.Name: "w", Type: "StringValue", Validators:
                [
                    {UnionId: null},
                    {UnionId: 0, Version: OfficeVersion.Office2010, Name: "StringValidator", Arguments: [{Value: percentage}]},
                    {UnionId: 0, Version: OfficeVersion.Office2010, Name: "NumberValidator"},
                    {UnionId: 1, Version: OfficeVersion.Office2013, Name: "StringValidator", Arguments: [{Value: percentage}]},
                    {UnionId: 1, Version: OfficeVersion.Office2013, Name: "NumberValidator"},
                ]
            } width, {QName.Name: "type"} unit])
        {
            throw NoLongerMatches(type.Name);
        }

        type.Attributes =
        [
            new()
            {
                QName = width.QName,
                PropertyName = width.PropertyName,
                Type = width.Type,
                Version = width.Version,
                PropertyComments = width.PropertyComments,
                Validators =
                [
                    .. width.Validators,
                    .. width.Validators
                        .Where(_ => _.Name == "StringValidator")
                        .Select(_ => new Validator
                        {
                            Name = _.Name,
                            Arguments =
                            [
                                new()
                                {
                                    Name = _.Arguments[0].Name,
                                    Type = _.Arguments[0].Type,
                                    Value = measure,
                                },
                            ],
                            Version = _.Version,
                            UnionId = _.UnionId,
                            IsInitialVersion = _.IsInitialVersion,
                        }),
                ],
            },
            unit,
        ];
    }

    const string percentage = @"-?[0-9]+(\.[0-9]+)?%";

    // As the data has it for the other lengths that can be negative
    const string measure = @"-?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)";

    /// <remarks>
    /// The order matters: the properties have it, and so does the table of OfficeOpenXml.Word.SchemaOrder.
    /// </remarks>
    static void InsertChildren(SchemaType type, TypedQName previous, params SchemaElement[] children)
    {
        var count = type.Children.TakeWhile(_ => !previous.Equals(_.Name)).Count() + 1;

        if (count > type.Children.Count)
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children = [.. type.Children.Take(count), .. children, .. type.Children.Skip(count)];
    }

    static readonly TypedQName lastRunProperty = "w:CT_OnOff/w:specVanish";

    static readonly SchemaElement[] highlight = [Element("w:CT_Highlight/w:highlight", "Highlight")];

    static readonly SchemaElement[] direction =
    [
        Element("w:CT_OnOff/w:rtl", "RightToLeftText"),
        Element("w:CT_OnOff/w:cs", "ComplexScript"),
    ];

    static readonly SchemaElement[] textEffects =
    [
        Element("w14:CT_Glow/w14:glow", "Glow"),
        Element("w14:CT_Shadow/w14:shadow", "Shadow14"),
        Element("w14:CT_Reflection/w14:reflection", "Reflection"),
        Element("w14:CT_TextOutlineEffect/w14:textOutline", "TextOutlineEffect"),
        Element("w14:CT_FillTextEffect/w14:textFill", "FillTextEffect"),
        Element("w14:CT_Scene3D/w14:scene3d", "Scene3D"),
        Element("w14:CT_Props3D/w14:props3d", "Properties3D"),
    ];

    static readonly SchemaElement[] typography =
    [
        Element("w14:CT_Ligatures/w14:ligatures", "Ligatures"),
        Element("w14:CT_NumForm/w14:numForm", "NumberingFormat"),
        Element("w14:CT_NumSpacing/w14:numSpacing", "NumberSpacing"),
        Element("w14:CT_StylisticSets/w14:stylisticSets", "StylisticSets"),
        Element("w14:CT_OnOff/w14:cntxtAlts", "ContextualAlternatives"),
    ];

    public static SchemaElement Element(TypedQName name, string property) =>
        new()
        {
            Name = name,
            PropertyName = property,
        };

    public static Particle Optional(TypedQName name, OfficeVersion version) =>
        new()
        {
            Name = name,
            InitialVersion = version,
            Occurs =
            [
                new()
                {
                    Max = 1
                },
            ],
        };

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
    /// The data has the type of c16r3:dataDisplayOptions16 for the extension of c:chart. So the extension couldn't have the uri
    /// that the standard requires, and not that element either, only its child. In MS-ODRAWXML 5.31 it is an element of its
    /// own, and Office writes it in an extension of every new chart. The data has the extensions of the types of charts right:
    /// a choice of the elements that Microsoft added and any other.
    /// </remarks>
    static void ReplaceExtensionOfCharts(SchemaNamespace schema)
    {
        TypedQName listName = "c:CT_ChartExtensionList/c:extLst";

        var list = schema.Types.FirstOrDefault(_ => listName.Equals(_.Name));
        var wrong = schema.Types.FirstOrDefault(_ => wrongChartExtension.Equals(_.Name));
        var ofPieCharts = schema.Types.FirstOrDefault(_ => _.Name.ToString() == "c:CT_PieChartExtension/c:ext");

        if (wrong is not {Attributes: [], Particle: {Kind: ParticleType.Sequence, Items.Count: 1}} ||
            ofPieCharts is not {Attributes: [{QName.Name: "uri"}], Particle: {Kind: ParticleType.Choice, Items: [.., {Kind: ParticleType.Any} any]}} ||
            list is not {Children: [{PropertyName: null} child], Particle: {Kind: ParticleType.Sequence, Items: [{InitialVersion: OfficeVersion.Office2019} item]}} ||
            !wrongChartExtension.Equals(child.Name) ||
            !wrongChartExtension.Equals(item.Name))
        {
            throw NoLongerMatches(listName);
        }

        var options = Element("c16r3:CT_DataDisplayOptions16/c16r3:dataDisplayOptions16", "DataDisplayOptions16");
        var extension = new SchemaType
        {
            Name = chartExtension,
            Summary = "Extension of a chart.",
            BaseClass = wrong.BaseClass,
            Attributes = ofPieCharts.Attributes,
            Children = [options],
            Particle = new()
            {
                Kind = ParticleType.Choice,
                Items =
                [
                    new()
                    {
                        Name = options.Name,
                        InitialVersion = OfficeVersion.Office2019,
                    },
                    any,
                ],
            },
        };

        schema.Types = [.. schema.Types.Select(_ => _ == wrong ? extension : _)];
        list.Children =
        [
            new()
            {
                Name = chartExtension
            },
        ];
        list.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items =
            [
                new()
                {
                    Name = chartExtension,
                    Occurs = item.Occurs,
                },
            ],
        };
    }

    /// <remarks>
    /// The standard only has the picture options for the series of bars and areas, which can be filled with a picture, and
    /// c:bubble3D for those of bubbles. Upstream's data has them for more, and its issue 1769 says that Office 2013 removed
    /// them. Upstream marked the properties as obsolete, and removes both in its pull request 1906.
    /// </remarks>
    static void RemovePictureOptions(SchemaType type) =>
        RemoveChildren(type, "c:CT_PictureOptions/c:pictureOptions");

    static void RemovePictureOptionsAndBubbles(SchemaType type) =>
        RemoveChildren(type, "c:CT_PictureOptions/c:pictureOptions", "c:CT_Boolean/c:bubble3D");

    static void RemoveChildren(SchemaType type, params TypedQName[] names)
    {
        if (type.Particle is not {Kind: ParticleType.Sequence} particle ||
            names.Any(name =>
                type.Children.All(_ => !name.Equals(_.Name)) ||
                particle.Items.All(_ => !name.Equals(_.Name))))
        {
            throw NoLongerMatches(type.Name);
        }

        type.Children = [.. type.Children.Where(_ => !names.Contains(_.Name))];
        particle.Items = [.. particle.Items.Where(_ => _.Name is null || !names.Contains(_.Name))];
    }

    /// <remarks>
    /// The data has c16r3:val, as the schema in MS-ODRAWXML 5.31 says. Excel 16.0 writes val, and reads both.
    /// </remarks>
    static void RemovePrefixOfValue(SchemaType type)
    {
        if (type.Attributes is not [{QName: {Prefix: "c16r3", Name: "val"}} value])
        {
            throw NoLongerMatches(type.Name);
        }

        type.Attributes =
        [
            new()
            {
                QName = QName.Parse(":val"),
                Type = value.Type,
                Version = value.Version,
                PropertyComments = value.PropertyComments,
                Validators = value.Validators,
            },
        ];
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

    public static InvalidOperationException NoLongerMatches(TypedQName type) => NoLongerMatches(type.ToString());

    static InvalidOperationException NoLongerMatches(QName type) => NoLongerMatches(type.ToString());

    static InvalidOperationException NoLongerMatches(string type) =>
        new($"The correction of '{type}' in SchemaCorrections no longer matches the schema files. Remove it if the files were corrected.");
}
