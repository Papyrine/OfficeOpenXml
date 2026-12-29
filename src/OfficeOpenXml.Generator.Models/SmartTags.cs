using OfficeOpenXml.Generator.Models;

/// <summary>
/// Adds smart tags, which the schema files don't have.
/// </summary>
/// <remarks>
/// Word 2003 and 2007 wrote them around the names, places and dates that they recognized. Word 2010 doesn't look for them
/// anymore, which is why Microsoft removed their classes from version 2.5 of the Open XML SDK. But they are still in the
/// standard, and Word 16.0 keeps them: it writes the tags of a document again, with their types in the settings.
/// <para>
/// Without classes, the runs in a smart tag are unknown elements too, so the text in it is missing where a document is
/// read by its runs.
/// </para>
/// </remarks>
static class SmartTags
{
    const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static readonly TypedQName smartTag = "w:CT_SmartTagRun/w:smartTag";
    static readonly TypedQName properties = "w:CT_SmartTagPr/w:smartTagPr";
    static readonly TypedQName tagType = "w:CT_SmartTagType/w:smartTagType";
    static readonly TypedQName doNotEmbed = "w:CT_OnOff/w:doNotEmbedSmartTags";
    static readonly TypedQName saveAsXml = "w:CT_OnOff/w:saveSmartTagsAsXml";

    static readonly TypedQName contentControl = "w:CT_SdtRun/w:sdt";
    static readonly TypedQName customXml = "w:CT_CustomXmlRun/w:customXml";
    static readonly TypedQName customXmlProperties = "w:CT_CustomXmlPr/w:customXmlPr";
    static readonly TypedQName attribute = "w:CT_XmlAttr/w:attr";

    static readonly StronglyTypedElement[] classes =
    [
        Class(smartTag, "SmartTagRun"),
        Class(properties, "SmartTagProperties"),
        Class(tagType, "SmartTagType"),
        Class(doNotEmbed, "DoNotEmbedSmartTags"),
        Class(saveAsXml, "SaveSmartTagsAsXml"),
    ];

    /// <remarks>
    /// The elements with runs aren't only those of Word. Equations have them too, as in the standard, and so do the
    /// conflicts that Word 2010 added.
    /// </remarks>
    public static void AddTo(SchemaNamespace schema)
    {
        foreach (var type in schema.Types)
        {
            AddToRuns(type);
        }

        if (schema.TargetNamespace != word)
        {
            return;
        }

        if (schema.Types.Any(_ => classes.Any(added => added.Name.Equals(_.Name))))
        {
            throw SchemaCorrections.NoLongerMatches(smartTag);
        }

        AddToSettings(Find("w:CT_Settings/w:settings"));
        AddToWebSettings(Find("w:CT_WebSettings/w:webSettings"));

        schema.Types = [.. schema.Types, .. CreateTypes(Find(customXml))];

        SchemaType Find(TypedQName name) =>
            schema.Types.FirstOrDefault(_ => name.Equals(_.Name)) ?? throw SchemaCorrections.NoLongerMatches(name);
    }

    /// <summary>
    /// Their classes, when <paramref name="names"/> are the ones for the namespace of Word.
    /// </summary>
    public static IEnumerable<StronglyTypedElement> ClassesFor(StronglyTypedElement[] names) =>
        names.Any(_ => customXml.Equals(_.Name)) ? classes : [];

    /// <remarks>
    /// In the standard, both groups with the content control of a run have a smart tag right before it. An abstract type,
    /// such as the one of w:ins and w:del, has a list of its elements. The particle is in the types that are based on it.
    /// </remarks>
    static void AddToRuns(SchemaType type)
    {
        var parent = type.Particle is { } particle ? FindParent(particle) : null;
        var isInList = type.AdditionalElements.Any(contentControl.Equals);

        if (parent is null && !isInList)
        {
            return;
        }

        if (type.Children.Any(_ => smartTag.Equals(_.Name)))
        {
            throw SchemaCorrections.NoLongerMatches(type.Name);
        }

        if (parent is not null)
        {
            parent.Items =
            [
                .. parent.Items.SelectMany<Particle, Particle>(_ => contentControl.Equals(_.Name)
                    ? [new() {Name = smartTag}, _]
                    : [_]),
            ];
        }

        if (isInList)
        {
            type.AdditionalElements = [.. type.AdditionalElements, smartTag];
        }

        type.Children =
        [
            .. type.Children.SelectMany<SchemaElement, SchemaElement>(_ => contentControl.Equals(_.Name)
                ? [new() {Name = smartTag}, _]
                : [_]),
        ];

        static Particle? FindParent(Particle particle) =>
            particle.Items.Any(_ => contentControl.Equals(_.Name))
                ? particle
                : particle.Items.Select(FindParent).FirstOrDefault(_ => _ is not null);
    }

    static void AddToSettings(SchemaType type)
    {
        Insert(
            type,
            "w:CT_ReadingModeInkLockDown/w:readModeInkLockDown",
            new()
            {
                Name = tagType,
                Occurs = [new()],
            });
        Insert(type, "w:CT_ShapeDefaults/w:shapeDefaults", Optional(doNotEmbed));
    }

    static void AddToWebSettings(SchemaType type) =>
        Insert(type, "w:CT_TargetScreenSz/w:targetScreenSz", Optional(saveAsXml), "SaveSmartTagsAsXml");

    static void Insert(SchemaType type, TypedQName previous, Particle added, string? property = null)
    {
        if (type.Particle is not {Kind: ParticleType.Sequence} particle ||
            !particle.Items.Any(_ => previous.Equals(_.Name)))
        {
            throw SchemaCorrections.NoLongerMatches(type.Name);
        }

        particle.Items =
        [
            .. particle.Items.SelectMany<Particle, Particle>(_ => previous.Equals(_.Name)
                ? [_, added]
                : [_]),
        ];
        type.Children =
        [
            .. type.Children.SelectMany<SchemaElement, SchemaElement>(_ => previous.Equals(_.Name)
                ? [_, new() {Name = added.Name!, PropertyName = property}]
                : [_]),
        ];
    }

    /// <remarks>
    /// A smart tag has the same content as w:customXml, after properties of its own.
    /// </remarks>
    static IEnumerable<SchemaType> CreateTypes(SchemaType customXmlRun)
    {
        if (customXmlRun.Particle is not {Kind: ParticleType.Sequence, Items: [{Name: { } first}, var content]} ||
            !customXmlProperties.Equals(first))
        {
            throw SchemaCorrections.NoLongerMatches(customXmlRun.Name);
        }

        yield return new()
        {
            Name = smartTag,
            Summary = "Inline-Level Smart Tag.",
            BaseClass = "OpenXmlCompositeElement",
            CompositeType = ParticleOrderType.OneSequence,
            Attributes =
            [
                Attribute("w:uri", "Smart Tag Namespace"),
                Attribute(
                    "w:element",
                    "Smart Tag Name",
                    new Validator
                    {
                        Name = "RequiredValidator",
                    },
                    new Validator
                    {
                        Name = "StringValidator",
                        IsInitialVersion = true,
                        Arguments =
                        [
                            new()
                            {
                                Type = ArgumentType.Boolean,
                                Name = "IsNcName",
                                Value = "True",
                            },
                        ],
                    }),
            ],
            Children =
            [
                new()
                {
                    Name = properties,
                    PropertyName = "SmartTagProperties",
                },
                .. customXmlRun.Children,
            ],
            Particle = Sequence(Optional(properties), content),
        };
        yield return new()
        {
            Name = properties,
            Summary = "Smart Tag Properties.",
            BaseClass = "OpenXmlCompositeElement",
            CompositeType = ParticleOrderType.OneSequence,
            Children =
            [
                new()
                {
                    Name = attribute,
                },
            ],
            Particle = Sequence(
                new Particle
                {
                    Name = attribute,
                    Occurs = [new()],
                }),
        };
        yield return new()
        {
            Name = tagType,
            Summary = "Supplementary Smart Tag Information.",
            BaseClass = "OpenXmlLeafElement",
            IsLeafElement = true,
            Attributes =
            [
                // The elements already have a property with the name NamespaceUri
                Attribute("w:namespaceuri", "Smart Tag Namespace", "SmartTagNamespace"),
                Attribute("w:name", "Smart Tag Name"),
                Attribute("w:url", "Smart Tag Supplemental URL"),
            ],
        };
        yield return Switch(doNotEmbed, "Remove Smart Tags When Saving.");
        yield return Switch(saveAsXml, "Save Smart Tag Data in XML Property Bag.");
    }

    static SchemaType Switch(TypedQName name, string summary) =>
        new()
        {
            Name = name,
            Summary = summary,
            BaseClass = "OnOffType",
            IsDerived = true,
            IsLeafElement = true,
        };

    static SchemaAttribute Attribute(QName name, string comments, params Validator[] validators) =>
        new()
        {
            QName = name,
            Type = "StringValue",
            PropertyComments = comments,
            Validators = validators,
        };

    static SchemaAttribute Attribute(QName name, string comments, string property) =>
        new()
        {
            QName = name,
            PropertyName = property,
            Type = "StringValue",
            PropertyComments = comments,
        };

    static StronglyTypedElement Class(TypedQName name, string className) =>
        new()
        {
            Name = name,
            ClassName = className,
        };

    static Particle Sequence(params Particle[] items) =>
        new()
        {
            Kind = ParticleType.Sequence,
            Items = items,
        };

    static Particle Optional(TypedQName name) =>
        new()
        {
            Name = name,
            Occurs =
            [
                new()
                {
                    Max = 1
                },
            ],
        };
}
