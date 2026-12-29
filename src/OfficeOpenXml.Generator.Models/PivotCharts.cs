using OfficeOpenXml.Generator.Models;

/// <summary>
/// Corrects what Excel writes for a pivot chart that has no pivot table on a worksheet, such as one directly on the data model.
/// </summary>
/// <remarks>
/// The chart has its source and its options in an extension of c:chartSpace, and the number format of its axes in one of the
/// axis (MS-ODRAWXML 2.6.1.20 and 2.6.1.21).
/// <para>
/// The data has the children of the source in the namespace of its type, c:, and no options. Excel 16.0 only reads the source
/// when they are in c15:, which is what it writes. With c:name, the chart isn't a pivot chart anymore. The list of extensions
/// is left as it is, because it isn't known to have any.
/// </para>
/// </remarks>
static class PivotCharts
{
    const string chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const string chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";

    static readonly TypedQName source = "c:CT_PivotSource/c15:pivotSource";
    static readonly TypedQName name = "c:ST_Xstring/c15:name";
    static readonly TypedQName format = "c:CT_UnsignedInt/c15:fmtId";
    static readonly TypedQName numberFormat = "c:CT_NumFmt/c15:numFmt";
    static readonly TypedQName options = "c14:CT_PivotOptions/c15:pivotOptions";

    static readonly StronglyTypedElement[] zones =
    [
        SchemaCorrections.Class("c14:CT_BooleanFalse/c15:dropZoneFilter", "DropZoneFilter"),
        SchemaCorrections.Class("c14:CT_BooleanFalse/c15:dropZoneCategories", "DropZoneCategories"),
        SchemaCorrections.Class("c14:CT_BooleanFalse/c15:dropZoneData", "DropZoneData"),
        SchemaCorrections.Class("c14:CT_BooleanFalse/c15:dropZoneSeries", "DropZoneSeries"),
        SchemaCorrections.Class("c14:CT_BooleanFalse/c15:dropZonesVisible", "DropZonesVisible"),
    ];

    static readonly StronglyTypedElement[] classes =
    [
        SchemaCorrections.Class(name, "PivotTableName"),
        SchemaCorrections.Class(format, "FormatId"),
        SchemaCorrections.Class(options, "PivotOptions"),
        .. zones,
    ];

    public static void Correct(SchemaNamespace schema)
    {
        if (schema.TargetNamespace == chart)
        {
            AddOptionsToExtension(Find("c:CT_ChartSpaceExtension/c:ext"));
        }
        else if (schema.TargetNamespace == chart2012)
        {
            if (schema.Types.Any(_ => classes.Any(added => added.Name.Equals(_.Name))))
            {
                throw SchemaCorrections.NoLongerMatches(options);
            }

            MoveChildrenOfSource(Find(source));
            AddPrefixToNumberFormat(Find(numberFormat));
            schema.Types = [.. schema.Types, .. CreateTypes()];
        }

        SchemaType Find(TypedQName type) =>
            schema.Types.FirstOrDefault(_ => type.Equals(_.Name)) ?? throw SchemaCorrections.NoLongerMatches(type);
    }

    /// <summary>
    /// Their classes, when <paramref name="names"/> are the ones for the namespace of charts in Office 2013.
    /// </summary>
    public static IEnumerable<StronglyTypedElement> ClassesFor(StronglyTypedElement[] names) =>
        names.Any(_ => source.Equals(_.Name)) ? classes : [];

    /// <remarks>
    /// Excel writes the options after the source, in the same extension. Before Office 2013 both are any element, so there can be
    /// more than one of those.
    /// </remarks>
    static void AddOptionsToExtension(SchemaType type)
    {
        if (type.Particle is not {Kind: ParticleType.Choice, Items: [.., {Name: { } last} known, {Kind: ParticleType.Any}]} particle ||
            !source.Equals(last))
        {
            throw SchemaCorrections.NoLongerMatches(type.Name);
        }

        type.Children = [.. type.Children, SchemaCorrections.Element(options, "PivotOptions2013")];
        particle.Items =
        [
            .. particle.Items.Take(particle.Items.Count - 2),
            new()
            {
                // Only a group can have a version
                Kind = ParticleType.Group,
                InitialVersion = OfficeVersion.Office2013,
                Items =
                [
                    new()
                    {
                        Kind = ParticleType.Sequence,
                        Items = [known, SchemaCorrections.Optional(options, OfficeVersion.Office2013)],
                    },
                ],
            },
            new()
            {
                Kind = ParticleType.Any,
                Occurs = [new()],
            },
        ];
    }

    static void MoveChildrenOfSource(SchemaType type)
    {
        if (type is not
            {
                Children: [{Name.QName: {Prefix: "c", Name: "name"}} first, {Name.QName: {Prefix: "c", Name: "fmtId"}} second, { } extensions],
                Particle: {Kind: ParticleType.Sequence, Items: [_, _, { } last]}
            })
        {
            throw SchemaCorrections.NoLongerMatches(type.Name);
        }

        type.Children = [Copy(first, name), Copy(second, format), extensions];
        type.Particle = new()
        {
            Kind = ParticleType.Sequence,
            Items = [Required(name), Required(format), last],
        };

        static SchemaElement Copy(SchemaElement child, TypedQName renamed) =>
            new()
            {
                Name = renamed,
                PropertyName = child.PropertyName,
                PropertyComments = child.PropertyComments,
            };

        static Particle Required(TypedQName child) =>
            new()
            {
                Name = child,
                InitialVersion = OfficeVersion.Office2013,
            };
    }

    /// <remarks>
    /// The data has the attributes without a prefix, as in c:numFmt. Excel 16.0 writes both with one, and ignores the format when
    /// either has none.
    /// </remarks>
    static void AddPrefixToNumberFormat(SchemaType type)
    {
        if (type.Attributes is not [{QName: {Prefix: "", Name: "formatCode"}}, {QName: {Prefix: "", Name: "sourceLinked"}}])
        {
            throw SchemaCorrections.NoLongerMatches(type.Name);
        }

        type.Attributes =
        [
            .. type.Attributes.Select(_ => new SchemaAttribute
            {
                QName = QName.Parse($"c:{_.QName.Name}"),
                PropertyName = _.PropertyName,
                Type = _.Type,
                Version = _.Version,
                PropertyComments = _.PropertyComments,
                Validators = _.Validators,
            }),
        ];
    }

    static IEnumerable<SchemaType> CreateTypes()
    {
        yield return new()
        {
            Name = name,
            Summary = "The name of the pivot table.",
            BaseClass = "OpenXmlLeafTextElement",
            IsDerived = true,
            IsLeafText = true,
            Version = OfficeVersion.Office2013,
        };

        yield return Leaf(
            format,
            "The id of the format.",
            new()
            {
                QName = QName.Parse(":val"),
                Type = "UInt32Value",
                PropertyComments = "Integer Value",
                Validators =
                [
                    new()
                    {
                        Name = "RequiredValidator"
                    },
                ],
            });

        yield return new()
        {
            Name = options,
            Summary = "The buttons that a pivot chart shows for its fields.",
            BaseClass = "OpenXmlCompositeElement",
            CompositeType = ParticleOrderType.OneSequence,
            Version = OfficeVersion.Office2013,
            Children = [.. zones.Select(_ => SchemaCorrections.Element(_.Name, _.ClassName))],
            Particle = new()
            {
                Kind = ParticleType.Sequence,
                Items = [.. zones.Select(_ => SchemaCorrections.Optional(_.Name, OfficeVersion.Office2013))],
            },
        };

        foreach (var zone in zones)
        {
            yield return Leaf(
                zone.Name,
                zone.ClassName == "DropZonesVisible"
                    ? "Whether the chart shows any of the buttons."
                    : "Whether the chart shows these buttons.",
                new()
                {
                    QName = QName.Parse(":val"),
                    Type = "BooleanValue",
                    PropertyComments = "Whether to show them, false by default",
                });
        }

        static SchemaType Leaf(TypedQName leaf, string summary, SchemaAttribute value) =>
            new()
            {
                Name = leaf,
                Summary = summary,
                BaseClass = "OpenXmlLeafElement",
                IsLeafElement = true,
                Version = OfficeVersion.Office2013,
                Attributes = [value],
            };
    }
}
