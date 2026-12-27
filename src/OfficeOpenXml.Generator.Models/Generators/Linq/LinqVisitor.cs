// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Models;

class LinqVisitor(OpenXmlGeneratorServices services)
{
    readonly Dictionary<QName, FieldInfo> fields = [];
    readonly HashSet<SchemaType> visitedTypes = [];
    readonly HashSet<string> classNames = [];

    public IReadOnlyDictionary<QName, FieldInfo> Visit()
    {
        foreach (var ns in services.DataSource.Namespaces)
        {
            VisitNamespace(ns);
        }

        return fields;
    }

    public void VisitNamespace(SchemaNamespace ns)
    {
        foreach (var type in ns.Types)
        {
            if (type.IsRootElement)
            {
                VisitType(type);
            }
        }
    }

    // The order in which the names are added decides the order of two fields that only differ by case
    void AddField(QName qname)
    {
        if (!fields.ContainsKey(qname))
        {
            fields.Add(qname, new(qname, services));
        }
    }

    public void VisitType(SchemaType type)
    {
        AddField(type.Name.QName);

        if (visitedTypes.Add(type))
        {
            foreach (var attribute in type.Attributes)
            {
                AddField(attribute.QName);
            }

            foreach (var child in type.Children)
            {
                VisitType(services.FindType(child.Name));
            }

            var @base = type.BaseClass;

            while (!string.IsNullOrEmpty(@base))
            {
                if (classNames.Add(@base!))
                {
                    foreach (var found in FindBaseClass(@base))
                    {
                        VisitType(found);
                        @base = found.BaseClass;
                    }

                    continue;
                }

                @base = null;
            }
        }
    }

    IEnumerable<SchemaType> FindBaseClass(string? className)
    {
        if (className is { })
        {
            // Fallback to known types implemented in the SDK
            if (knownBaseClasses.TryGetValue(className, out var known))
            {
                foreach (var typeName in known)
                {
                    if (services.TryFindType(typeName, out var type))
                    {
                        yield return type;
                    }
                }
            }
            else if (services.DataSource.TypedClasses.FirstOrDefault(_ => _.ClassName == className) is { } @class && services.TryFindType(@class.Name, out var found))
            {
                yield return found;
            }
        }
    }

    // This is for custom base classes the SDK adds that are not fully in the dataset so that the LINQ generation can pick them up and include them in the output
    static readonly Dictionary<string, IEnumerable<TypedQName>> knownBaseClasses = new()
    {
        {
            "SdtElement", ["w:CT_SdtPr/w:sdtPr", "w:CT_SdtPr/w:sdtEndPr"]
        },
    };
}
