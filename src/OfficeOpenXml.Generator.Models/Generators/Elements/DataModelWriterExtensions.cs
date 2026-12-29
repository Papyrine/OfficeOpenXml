// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Editor;
using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator.Generators.Elements;

public static class DataModelWriterExtensions
{
    public static class AttributeStrings
    {
        public const string ObsoleteClassWarn = """[Obsolete("Unused class, will be removed in a future version.", false)]""";
        public const string ObsoletePropertyWarn = """[Obsolete("Unused property, will be removed in a future version.", false)]""";
        public const string ObsoletePropertyError = """[Obsolete("Unused property, will be removed in a future version.", true)]""";
        public const string ObsoleteAttributeWarn = """[Obsolete("Unused attribute, will be removed in a future version.", false)]""";
        public const string ObsoleteAttributeError = """[Obsolete("Unused attribute, will be removed in a future version.", true)]""";
        public const string ObsoleteChildWarn = """[Obsolete("Obsolete child element, will be removed in a future version.", false)]""";
        public const string EditorBrowsableAlways = "[System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Always)] ";
        public const string EditorBrowsableAdvanced = "[System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Advanced)] ";
        public const string EditorBrowsableNever = "[System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)] ";
    }

    static readonly List<string> obsoletePropertyWarnList =
    [
        AttributeStrings.ObsoletePropertyWarn,
        AttributeStrings.EditorBrowsableNever,
    ];

    static readonly List<string> obsoleteClassErrorList =
    [
        AttributeStrings.ObsoleteClassWarn,
        AttributeStrings.EditorBrowsableNever,
    ];

    static readonly List<string> obsoleteChildWarnList =
    [
        AttributeStrings.ObsoleteChildWarn,
        AttributeStrings.EditorBrowsableNever,
    ];

    // Use this dictionary to add attributes like ObsoleteAttribute or other directives to classes, child elements or attributes.
    static readonly Dictionary<TypedQName, Dictionary<TypedQName, List<string>>> attributeData =
        new()
        {
            // Example with annotations:
            // {
            //  This is the containing complex type class, in the json metadata, this comes from the fully qualified "Name": "c:CT_BubbleSer/c15:ser",
            //  "c:CT_BubbleSer/c15:ser",
            //  new Dictionary<TypedQName, List<string>>()
            //  {
            //        {
            //              This is an example of obsoleting the whole class.
            //              In the json metadata:
            //                    Use the same fully qualified name as the class, for example "Name": "c:CT_BubbleSer/c15:ser",
            //              "c:CT_BubbleSer/c15:ser",
            //              obsoleteClassErrorList
            //        },
            //        {
            //              This is an example obsoleting a child element (property in C#)
            //              In the json metadata:
            //                    For child elements, this comes from "Name": "c:CT_PictureOptions/c:pictureOptions",
            //              "c:CT_PictureOptions/c:pictureOptions",
            //              obsoletePropertyWarnList
            //        },
            //        {
            //              This is an example obsoleting a child attribute (property in C#)
            //              In the json metadata: use for example "QName" converted to a TypedQName string using the C# type from the
            //              Type property with no prefix: ":StringValue/:formatCode",
            //              ":StringValue/:formatCode",
            //              ObsoleteAttributeWarnList
            //        },
            //  }
            // },
            {
                "c:CT_BubbleSer/c15:ser", new()
                {
                    {
                        "c:CT_PictureOptions/c:pictureOptions", obsoletePropertyWarnList
                    },
                }
            },
            {
                "c:CT_LineSer/c15:ser", new()
                {
                    {
                        "c:CT_PictureOptions/c:pictureOptions", obsoletePropertyWarnList
                    },
                }
            },
            {
                "c:CT_PieSer/c15:ser", new()
                {
                    {
                        "c:CT_PictureOptions/c:pictureOptions", obsoletePropertyWarnList
                    },
                }
            },
            {
                "c:CT_RadarSer/c15:ser", new()
                {
                    {
                        "c:CT_PictureOptions/c:pictureOptions", obsoletePropertyWarnList
                    },
                }
            },
            {
                "c:CT_SurfaceSer/c15:ser", new()
                {
                    {
                        "c:CT_PictureOptions/c:pictureOptions", obsoletePropertyWarnList
                    },
                    {
                        "c:CT_Boolean/c:bubble3D", obsoletePropertyWarnList
                    },
                }
            },
            {
                "xlpda:CT_PivotCacheDynamicArray/xlpda:pivotCacheDynamicArray", new()
                {
                    {
                        "xlpda:CT_PivotCacheDynamicArray/xlpda:pivotCacheDynamicArray", obsoleteClassErrorList
                    },
                }
            },
            {
                "xprd:CT_PivotCacheRichInfo/xprd:richInfo", new()
                {
                    {
                        "xprd:CT_PivotCacheRichInfo/xprd:richInfo", obsoleteClassErrorList
                    },
                }
            },
            {
                "x:CT_PivotCacheDefinitionExtension/x:ext", new()
                {
                    {
                        "xprd:CT_PivotCacheRichInfo/xprd:richInfo", obsoleteChildWarnList
                    },
                }
            },
        };

    public static bool GetDataModelSyntax(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaNamespace model)
    {
        foreach (var ns in GetNamespaces(model, services).Distinct().Order(StringComparer.Ordinal))
        {
            writer.Write("using ");
            writer.Write(ns);
            writer.WriteLine(';');
        }

        writer.WriteLine();

        writer.Write("namespace ");
        writer.Write(services.GetNamespaceApi(model.TargetNamespace));
        writer.WriteLine(';');
        writer.WriteLine();

        var delimiter = writer.TrackDelimiter(separator: string.Empty, newLineCount: 2);

        writer.WriteNamespaceConstants(services, model, ref delimiter);

        foreach (var type in model.Types)
        {
            if (IsSkipped(type))
            {
                continue;
            }

            delimiter.AddDelimiter();
            writer.WriteType(services, type);
        }

        foreach (var @enum in model.Enums)
        {
            delimiter.AddDelimiter();
            writer.WriteEnumType(@enum);
        }

        return delimiter.Count > 0;
    }

    // TODO: remove this if this line:
    //  <xsd:element name="openxmlsdk_49BECFFA_3B03_4D13_8272_D6CCB22579E3" type="xsd:unsignedInt" />
    // is removed from O16Path_V30.xml
    static bool IsSkipped(SchemaType type)
        => type.Name.QName.Name == "openxmlsdk_49BECFFA_3B03_4D13_8272_D6CCB22579E3";

    // The addresses of the namespaces in the names of the file's elements, which each have two. The class is only for
    // the file, so that every file says what its prefixes mean. The compiler copies constants to where they are used,
    // so nothing needs the class once the library is built.
    static void WriteNamespaceConstants(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaNamespace model, ref Delimiter delimiter)
    {
        var prefixes = model.Types
            .Where(_ => !IsSkipped(_))
            .SelectMany(_ => new[]
            {
                _.Name.QName.Prefix,
                _.Name.Type.Prefix
            })
            .Where(_ => _.Length > 0)
            .Distinct()
            .Order(StringComparer.Ordinal)
            .ToList();

        if (prefixes.Count == 0)
        {
            return;
        }

        delimiter.AddDelimiter();
        writer.WriteLine("file static class Ns");

        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            foreach (var prefix in prefixes)
            {
                writer.Write("public const string ");
                writer.Write(prefix);
                writer.Write(" = ");
                writer.WriteString(services.GetNamespaceInfo(prefix).Uri);
                writer.WriteLine(';');
            }
        }
    }

    static string GetBaseName(SchemaType type)
    {
        if (type.IsPart)
        {
            return "OpenXmlPartRootElement";
        }

        return type.BaseClass;
    }

    // Without endLastLine, the last line is left open, as a block is. What separates the members then starts the next line
    static void WriteTypeDetails(this IndentedTextWriter writer, SchemaType element, bool endLastLine)
    {
        // Some types don't hide a field of a base class, so their "new" gets CS0109. The start of the file turns that off
        writer.Write("internal static readonly new OpenXmlSchemaType ElementType = new(");
        writer.WriteQName(element.Name.QName);
        writer.Write(", ");
        writer.WriteQName(element.Name.Type);
        writer.Write(");");

        if (endLastLine)
        {
            writer.WriteLine();
        }
    }

    static void WriteType(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType element)
    {
        writer.WriteDocumentationComment(BuildTypeComments(services, element));

        if (attributeData.TryGetValue(element.Name, out var ctAttributeData))
        {
            // if the fully qualified CT/tag name is also one of the children of the dictionary that means the attributes of that
            // child's list need to be applied to the whole class, for example, if we're obsoleting an entire class.
            if (ctAttributeData.TryGetValue(element.Name, out var attributeStrings))
            {
                foreach (var attributeString in attributeStrings)
                {
                    writer.WriteLine(attributeString);
                }
            }
        }

        writer.Write("public ");

        if (element.IsAbstract)
        {
            writer.Write("abstract ");
        }

        var className = services.FindClassName(element.Name, fullyQualified: false);

        writer.Write("partial class ");
        writer.Write(className);
        writer.Write(" : ");
        writer.WriteLine(GetBaseName(element));

        using (writer.AddBlock(new()
               {
                   AddNewLineBeforeClosing = true,
                   IncludeTrailingNewline = false
               }))
        {
            var delimiter = writer.TrackDelimiter(separator: string.Empty, newLineCount: 2);

            delimiter.AddDelimiter();

            // A leaf element that isn't text has no other constructor, so the compiler adds this one:
            // public, or protected for an abstract class
            var hasConstructors = !element.IsLeafElement || element.IsLeafText;

            writer.WriteTypeDetails(element, endLastLine: hasConstructors);

            if (hasConstructors)
            {
                writer.WriteLineNoTabs();

                // The constructors have no comments: they would only say what the signatures do
                writer.Write(element.GetAccessibility());
                writer.Write(' ');
                writer.Write(className);
                writer.Write("() { }");
            }

            writer.WriteConstructors(services, element, ref delimiter);

            foreach (var attribute in element.Attributes)
            {
                delimiter.AddDelimiter();

                if (attributeData.TryGetValue(element.Name, out var attrAttributeData) &&
                    attrAttributeData.TryGetValue($":{attribute.Type}/{attribute.QName}", out var attrAttributeStrings))
                {
                    writer.WriteAttributeProperty(services, element, attribute, attrAttributeStrings);
                }
                else
                {
                    writer.WriteAttributeProperty(services, element, attribute);
                }
            }

            delimiter.AddDelimiter();
            writer.WriteMetadata(services, element);

            if (!(element.IsDerived || element.CompositeType == ParticleOrderType.Other))
            {
                foreach (var node in element.Children)
                {
                    if (attributeData.TryGetValue(element.Name, out var childAttributeData)
                        && childAttributeData.TryGetValue(node.Name, out var childAttributeStrings))
                    {
                        writer.WriteElement(services, element, node, ref delimiter, childAttributeStrings);
                    }
                    else
                    {
                        writer.WriteElement(services, element, node, ref delimiter);
                    }
                }
            }

            if (!element.IsAbstract)
            {
                delimiter.AddDelimiter();
                writer.Write("public override OpenXmlElement CloneNode(bool deep) => CloneImp<");
                writer.Write(className);
                writer.Write(">(deep);");
            }

            if (element.IsPart)
            {
                writer.GetPartLoadMethods(element, className, ref delimiter);
            }
        }

        static DocumentCommentOptions BuildTypeComments(OpenXmlGeneratorServices services, SchemaType element)
        {
            var list = new List<string>();

            foreach (var child in element.KnownChildren)
            {
                var name = services.FindCrefName(child, element);
                list.Add($"""<see cref="{name}" /> <c>&lt;{child.QName}></c>""");
            }

            var paragraphs = list.Count == 0
                ? null
                : new Paragraphs
                {
                    "Child types:",
                    list,
                };

            Paragraphs summary = [];

            if (SaysMoreThanClassName(element.Summary, services.FindClassName(element.Name, fullyQualified: false)))
            {
                summary.Add(element.Summary);
            }

            // Office 2007 is the earliest version there is, so only a later one is worth a line
            if (element.Version > OfficeVersion.Office2007)
            {
                summary.Add($"This class is available in {element.Version.ToFormattedString()} and above.");
            }

            // A base class that is no element has no name to give
            if (!element.Name.QName.IsEmpty)
            {
                summary.Add($"The {element.Name.QName.Prefix}:{element.Name.QName.Name} element.");
            }

            return new()
            {
                Summary = summary,
                Remarks = paragraphs,
                TrailingNewLineTabs = false,
            };
        }
    }

    static void WriteMetadata(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType containingType)
    {
        var attributes = containingType.Attributes;

        writer.WriteLine("internal override void ConfigureMetadata(ElementMetadata.Builder builder)");

        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            writer.WriteLine("base.ConfigureMetadata(builder);");

            foreach (var v in containingType.Validators)
            {
                writer.Write("builder.AddValidator");

                if (v.Type is not null)
                {
                    writer.Write('<');
                    writer.Write(services.ShortenTypeArgument(services.GetSimpleType(v.Type, v.IsList), containingType));
                    writer.Write('>');
                }

                writer.Write('(');
                writer.WriteValidator(v);
                writer.WriteLine(");");
            }

            if (!containingType.Name.QName.IsEmpty)
            {
                writer.WriteLine("builder.SetSchema(ElementType);");
            }

            if (containingType is
                {
                    IsAbstract: false,
                    Version: > OfficeVersion.Office2007
                })
            {
                writer.Write("builder.Availability = ");
                writer.WriteItem(containingType.Version);
                writer.WriteLine(';');
            }

            if (!containingType.IsDerived)
            {
                foreach (var child in containingType.KnownChildren)
                {
                    var className = services.FindClassName(child, containingType);

                    // One lambda in each class, shared by all that have it as a child, would be less code. But the compiler
                    // puts it in a type of its own, and loading one for every child made a first document 5% slower to create
                    writer.Write("builder.AddChild(");
                    writer.Write(className);
                    writer.Write(".ElementType, static () => new ");
                    writer.Write(className);
                    writer.WriteLine("());");
                }
            }

            foreach (var attribute in attributes)
            {
                writer.Write("builder.AddAttribute<");
                writer.Write(services.ShortenTypeArgument(attribute.Type, containingType));
                writer.Write(">(");
                writer.WriteItem(attribute.QName);
                writer.Write(", nameof(");
                writer.Write(attribute.PropertyName);
                writer.Write(')');
                writer.WriteAttributeValidators(services, containingType, attribute);
                writer.WriteLine(");");
            }

            if (containingType.Lengths.Count > 0)
            {
                writer.Write("builder.AllowUnits(");
                writer.WriteJoin(", ", containingType.Lengths.Select(_ => $"\"{_}\""));
                writer.WriteLine(");");
            }

            if (containingType.Particle is not null)
            {
                writer.Write("builder.Particle = ");
                writer.WriteParticle(services, containingType, containingType.Particle);
                writer.WriteLine(';');
            }

            StringSchematronVisitor.WriteSchematrons(writer, "builder", services.GetSchematrons(containingType.Name.QName));
        }
    }

    static void WriteAttributeValidators(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType containingType, SchemaAttribute attribute)
    {
        if (attribute.Validators.Count == 0)
        {
            return;
        }

        // The library has a method that takes one validator, so that doesn't need a lambda. One with a type does
        if (attribute.Validators is [{UnionId: null, Type: null} single])
        {
            writer.Write(", ");
            writer.WriteValidator(single);
            return;
        }

        writer.WriteLine(", _ =>");

        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            var union = attribute.Validators.GroupBy(_ => _.UnionId);

            foreach (var group in union.OrderBy(static _ => _.Key))
            {
                if (group.Key is null)
                {
                    AddValidators("_", group);
                }
                else
                {
                    writer.WriteLine("_.AddUnion(union =>");
                    using (writer.AddBlock(new()
                           {
                               IncludeTrailingNewline = false
                           }))
                    {
                        AddValidators("union", group);
                    }

                    writer.WriteLine(");");
                }
            }
        }

        void AddValidators(string name, IEnumerable<Validator> validators)
        {
            foreach (var validator in validators)
            {
                writer.Write(name);
                writer.Write(".AddValidator");

                if (validator.Type is not null)
                {
                    writer.Write('<');
                    writer.Write(services.ShortenTypeArgument(services.GetSimpleType(validator.Type, validator.IsList), containingType));
                    writer.Write('>');
                }

                writer.Write('(');
                writer.WriteValidator(validator);
                writer.WriteLine(");");
            }
        }
    }

    static void WriteElement(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType parent, SchemaElement element, ref Delimiter delimiter, List<string>? attributeStrings = null)
    {
        if (element.PropertyName is not {Length: > 0} propertyName)
        {
            return;
        }

        var className = services.FindClassName(element.Name, parent);

        delimiter.AddDelimiter();
        writer.WriteElementComment(services, parent, element, propertyName);

        if (attributeStrings is not null)
        {
            foreach (var attributeString in attributeStrings)
            {
                writer.WriteLine(attributeString);
            }
        }

        writer.Write("public ");
        writer.Write(className);
        writer.Write("? ");
        writer.Write(element.PropertyName);
        writer.Write(" { get => GetElement(");
        writer.Write(className);
        writer.Write(".ElementType) as ");
        writer.Write(className);
        writer.Write("; set => SetElement(value, ");
        writer.Write(className);
        writer.Write(".ElementType); }");
    }

    // The namespace is one of the constants from WriteNamespaceConstants
    static void WriteQName(this IndentedTextWriter writer, QName qname)
    {
        writer.Write("new(");

        if (qname.Prefix.Length == 0)
        {
            writer.WriteString(string.Empty);
        }
        else
        {
            writer.Write("Ns.");
            writer.Write(qname.Prefix);
        }

        writer.Write(", ");
        writer.WriteString(qname.Name);
        writer.Write(')');
    }

    static void WriteAttributeProperty(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType parent, SchemaAttribute attribute, List<string>? attributeStrings = null)
    {
        var type = services.ShortenTypeArgument(attribute.Type, parent);

        writer.WriteAttributeComment(attribute);

        if (attributeStrings is not null)
        {
            foreach (var attributeString in attributeStrings)
            {
                writer.WriteLine(attributeString);
            }
        }

        writer.Write("public ");
        writer.Write(type);
        writer.Write("? ");
        writer.Write(attribute.PropertyName);
        writer.Write(" { get => GetAttribute<");
        writer.Write(type);
        writer.Write(">(); set => SetAttribute(value); }");
    }

    // Words that a comment can add to a name without saying more: "Linked to Source" for sourceLinked
    static readonly HashSet<string> fillerWords =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "a",
        "an",
        "and",
        "as",
        "at",
        "by",
        "for",
        "from",
        "in",
        "is",
        "of",
        "on",
        "or",
        "the",
        "to",
        "with"
    ];

    // The comment of a property for a child element: its tag, which the name of the property doesn't give. The
    // description in the data is nearly always the name of the property again, or the summary of the class of the
    // element, so it is only written when it is neither.
    static void WriteElementComment(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType parent, SchemaElement element, string propertyName)
    {
        List<string> sentences = [];
        var name = element.Name.QName;
        var type = services.FindType(element.Name);
        var comments = element.PropertyComments;

        if (SaysMoreThanNames(comments, name.Name, propertyName) &&
            !Words(comments).SetEquals(Words(type.Summary)))
        {
            sentences.Add(comments.Trim().TrimEnd('.'));
        }

        if (type.Version.IfNewerThan(parent.Version) is { } version)
        {
            sentences.Add($"Only available in {version.ToFormattedString()} and later");
        }

        sentences.Add($"Represents {name}");

        writer.WriteSummaryLine(string.Join(". ", sentences));
    }

    // The comment of a property for an attribute: only what the name of the property doesn't say, on one line because
    // there are thousands of them. Many have no comment at all.
    static void WriteAttributeComment(this IndentedTextWriter writer, SchemaAttribute attribute)
    {
        List<string> sentences = [];
        var name = attribute.QName;
        var propertyName = attribute.PropertyName;
        var comments = attribute.PropertyComments;

        if (SaysMoreThanNames(comments, name.Name, propertyName))
        {
            sentences.Add(comments.Trim().TrimEnd('.'));
        }

        if (attribute.Version.IfNewerThan(OfficeVersion.Office2007) is { } version)
        {
            sentences.Add($"Only available in {version.ToFormattedString()} and later");
        }

        if (!string.IsNullOrEmpty(name.Prefix) || !IsNamedAfter(propertyName, name.Name))
        {
            sentences.Add($"Represents {name} in the schema");
        }

        if (sentences.Count > 0)
        {
            writer.WriteSummaryLine(string.Join(". ", sentences));
        }
    }

    // The comment in the data is often only the words of a name again: "Drag To Row" for dragToRow, or "Rotation" for
    // the Rotation property of rot.
    static bool SaysMoreThanNames([NotNullWhen(true)] string? comments, string name, string propertyName)
    {
        if (string.IsNullOrWhiteSpace(comments))
        {
            return false;
        }

        var words = Words(comments!);

        return !words.SetEquals(Words(name)) &&
               !words.SetEquals(Words(propertyName));
    }

    // Most summaries of classes in the data are "Defines the X Class.", and many others are the words of the name:
    // "Layout Node." for LayoutNode.
    static bool SaysMoreThanClassName(string summary, string className)
    {
        if (summary == $"Defines the {className} Class.")
        {
            return false;
        }

        return SaysMoreThanNames(summary, className, className);
    }

    // Whether the property has the name of the attribute or element, with a capital. Then the name isn't worth
    // repeating.
    static bool IsNamedAfter(string property, string name)
        => name.Length == property.Length &&
           char.ToUpperInvariant(name[0]) == property[0] &&
           string.CompareOrdinal(name, 1, property, 1, name.Length - 1) == 0;

    // The version to mention, for something that came later than what it is part of
    static OfficeVersion? IfNewerThan(this OfficeVersion version, OfficeVersion other)
    {
        if (version is OfficeVersion.None || other is OfficeVersion.None || version <= other)
        {
            return null;
        }

        return version;
    }

    // The words of a name such as flipH or XMLFile, or of a sentence, without the filler words
    static HashSet<string> Words(string text)
    {
        var words = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var start = 0;

        for (var index = 0; index <= text.Length; index++)
        {
            var isEnd = index == text.Length || !char.IsLetterOrDigit(text[index]);

            if (!isEnd && !StartsWord(text, index))
            {
                continue;
            }

            if (index > start)
            {
                var word = text[start..index];

                if (!fillerWords.Contains(word))
                {
                    words.Add(word);
                }
            }

            start = index;

            // A separator isn't part of the next word
            if (isEnd)
            {
                start++;
            }
        }

        return words;
    }

    // A capital starts a word after a small letter or a digit, and so does the last capital of several before a small
    // letter: the F of XMLFile.
    static bool StartsWord(string text, int index)
    {
        if (index == 0 || !char.IsUpper(text[index]))
        {
            return false;
        }

        var previous = text[index - 1];

        if (char.IsLower(previous) || char.IsDigit(previous))
        {
            return true;
        }

        return char.IsUpper(previous) &&
               index + 1 < text.Length &&
               char.IsLower(text[index + 1]);
    }

    // The comment of a member of an enum, by the rule for the properties of attributes: only what the name doesn't say
    static void WriteEnumMemberComment(this IndentedTextWriter writer, SchemaEnum som, SchemaEnumFacet facet, string name)
    {
        List<string> sentences = [];
        var comments = WithoutEnumName(facet.Comments);

        if (SaysMoreThanNames(comments, facet.Value, name))
        {
            sentences.Add(comments.Trim().TrimEnd('.'));
        }

        if (facet.Version.IfNewerThan(som.Version) is { } version)
        {
            sentences.Add($"Only available in {version.ToFormattedString()} and later");
        }

        if (!IsNamedAfter(name, facet.Value))
        {
            sentences.Add($"Represents \"{facet.Value}\" in the schema");
        }

        if (sentences.Count > 0)
        {
            writer.WriteSummaryLine(string.Join(". ", sentences));
        }
    }

    // Some descriptions in the data have the name of the enum, and then the member in brackets: "Rectangle Alignment
    // Enum ( Top Left )". Only what is in the brackets is about the member.
    static string WithoutEnumName(string comments)
    {
        const string marker = " Enum (";
        var start = comments.IndexOf(marker, StringComparison.Ordinal);
        var end = comments.LastIndexOf(')');

        if (start < 0 || end < start + marker.Length)
        {
            return comments;
        }

        return comments[(start + marker.Length)..end].Trim();
    }

    // Words that say what an enum is, and nothing about this one
    static readonly HashSet<string> enumWords =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "Definition",
        "Enum",
        "Enumeration",
        "Type",
        "Types",
        "Value",
        "Values"
    ];

    // An enum without a summary in the data gets "Defines the X enumeration.", and many of the others have the words
    // of the name: "Text Wrapping Types" for TextWrappingValues.
    static bool SaysMoreThanEnumName(SchemaEnum som)
    {
        if (string.IsNullOrWhiteSpace(som.Summary) ||
            som.Summary == $"Defines the {som.Name} enumeration.")
        {
            return false;
        }

        var summary = Words(som.Summary);
        var name = Words(som.Name);

        summary.ExceptWith(enumWords);
        name.ExceptWith(enumWords);

        return !summary.SetEquals(name);
    }

    static void WriteEnumType(this IndentedTextWriter writer, SchemaEnum som)
    {
        if (SaysMoreThanEnumName(som))
        {
            writer.WriteSummaryLine(som.Summary);
        }

        writer.Write("public readonly record struct ");
        writer.Write(som.Name);
        writer.Write(" : IEnumValue, IEnumValueFactory<");
        writer.Write(som.Name);
        writer.WriteLine('>');

        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            writer.WriteLine("private readonly string? _value;");

            writer.Write("public ");
            writer.Write(som.Name);
            writer.WriteLine("(string value) => _value = value;");

            writer.Write(som.Name);
            writer.Write(" IEnumValueFactory<");
            writer.Write(som.Name);
            writer.WriteLine(">.Create(string name) => new(name);");

            writer.Write("bool IEnumValue.IsValid => InternalValue is ");
            writer.WriteJoin(" or ", som.Facets.Select(_ => $"\"{_.Value}\""));
            writer.WriteLine(';');

            writer.WriteLine("string IEnumValue.Value => InternalValue;");

            writer.Write("private string InternalValue => _value ?? ");
            writer.WriteString(som.Facets[0].Value);
            writer.WriteLine(';');

            if (som.Facets.Any(_ => _.Version > som.Version))
            {
                writer.WriteLine("FileFormatVersions IEnumValue.Version => InternalValue switch");
                using (writer.AddBlock(new()
                       {
                           IncludeSemiColon = true
                       }))
                {
                    foreach (var f in som.Facets)
                    {
                        if (f.Version > som.Version)
                        {
                            writer.WriteString(f.Value, isConstant: true);
                            writer.Write(" => ");
                            writer.WriteEnum("FileFormatVersions", f.Version);
                            writer.WriteLine(',');
                        }
                    }

                    writer.Write("_ => ");
                    writer.WriteEnum("FileFormatVersions", som.Version);
                    writer.WriteLine(',');
                }
            }
            else
            {
                writer.Write("FileFormatVersions IEnumValue.Version => ");
                writer.WriteEnum("FileFormatVersions", som.Version);
                writer.WriteLine(';');
            }

            foreach (var f in som.Facets)
            {
                var name = f.Name;

                // A member can't have the name of its type
                if (som.Name == name)
                {
                    name += "Value";
                }

                writer.WriteEnumMemberComment(som, f, name);

                writer.Write("public static ");
                writer.Write(som.Name);
                writer.Write(' ');
                writer.Write(name);
                writer.Write(" => new(");
                writer.WriteString(f.Value);
                writer.WriteLine(");");
            }
        }
    }

    static void GetPartLoadMethods(this IndentedTextWriter writer, SchemaType type, string className, ref Delimiter delimiter)
    {
        delimiter.AddDelimiter();

        writer.Write("internal ");
        writer.Write(className);
        writer.Write('(');
        writer.Write(type.Part);
        writer.Write(" ownerPart) : base(ownerPart) { }");

        delimiter.AddDelimiter();

        writer.WriteDocumentationComment(new DocumentCommentOptions
        {
            Summary = $"Loads the DOM from the {type.Part}",
            Parameters = new()
            {
                {
                    "openXmlPart", "Specifies the part to be loaded."
                },
            },
        });
        writer.Write("public void Load(");
        writer.Write(type.Part);
        writer.WriteLine(" openXmlPart)");
        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            writer.WriteLine("LoadFromPart(openXmlPart);");
        }

        delimiter.AddDelimiter();

        writer.WriteDocumentationComment(new DocumentCommentOptions
        {
            Summary = $"Saves the DOM into the {type.Part}.",
            Parameters = new()
            {
                {
                    "openXmlPart", "Specifies the part to save to."
                },
            },
        });
        writer.Write("public void Save(");
        writer.Write(type.Part);
        writer.WriteLine(" openXmlPart)");
        using (writer.AddBlock(new()
               {
                   IncludeTrailingNewline = false
               }))
        {
            writer.WriteLine("base.SaveToPart(openXmlPart);");
        }

        delimiter.AddDelimiter();

        writer.WriteDocumentationComment($"Gets the {type.Part} associated with this element.");
        writer.Write("public ");
        writer.Write(type.Part);
        writer.Write("? ");
        writer.Write(type.Part);
        writer.Write(" { get => OpenXmlPart as ");
        writer.Write(type.Part);
        writer.Write("; internal set => OpenXmlPart = value; }");
    }

    static void WriteConstructors(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType element, ref Delimiter delimiter)
    {
        var className = services.FindClassName(element.Name, fullyQualified: false);

        if (element.IsLeafText)
        {
            delimiter.AddDelimiter();
            writer.Write(element.GetAccessibility());
            writer.Write(' ');
            writer.Write(className);
            writer.Write("(string text) : base(text) { }");

            delimiter.AddDelimiter();
            writer.WriteLine("internal override OpenXmlSimpleType InnerTextToValue(string text)");
            using (writer.AddBlock(new()
                   {
                       IncludeTrailingNewline = false
                   }))
            {
                writer.Write("return new ");
                writer.Write(services.ShortenTypeArgument(services.GetSimpleType(element.Name.Type, false), element));
                writer.Write(" { InnerText = text };");
                writer.WriteLine();
            }
        }
        else if (!element.IsLeafElement)
        {
            delimiter.AddDelimiter();
            writer.Write(element.GetAccessibility());
            writer.Write(' ');
            writer.Write(className);
            writer.Write("(IEnumerable<OpenXmlElement> childElements) : base(childElements) { }");

            delimiter.AddDelimiter();
            writer.Write(element.GetAccessibility());
            writer.Write(' ');
            writer.Write(className);
            writer.Write("(params OpenXmlElement[] childElements) : base(childElements) { }");

            delimiter.AddDelimiter();
            writer.Write(element.GetAccessibility());
            writer.Write(' ');
            writer.Write(className);
            writer.Write("(string outerXml) : base(outerXml) { }");
        }
    }

    static string GetAccessibility(this SchemaType element)
        => element.IsAbstract ? "protected" : "public";

    static IEnumerable<string> GetNamespaces(SchemaNamespace model, OpenXmlGeneratorServices services)
    {
        yield return "System";
        yield return "System.Collections.Generic";
        yield return "System.IO.Packaging";
        yield return "OfficeOpenXml.Packaging";

        yield return "OfficeOpenXml";

        var prefix = services.GetNamespaceInfoByUri(model.TargetNamespace).Prefix;
        var namespaces = model.Types
            .SelectMany(_ => _.Elements)
            .Select(_ => _.Name!.Type.Prefix)
            .Where(_ => _ != prefix)
            .Distinct()
            .Select(services.GetNamespaceApiByPrefix);

        foreach (var item in namespaces)
        {
            if (item is not null)
            {
                yield return item;
            }
        }
    }
}
