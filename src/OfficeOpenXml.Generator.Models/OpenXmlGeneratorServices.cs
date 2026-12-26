// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

namespace OfficeOpenXml.Generator;

public class OpenXmlGeneratorServices
{
    readonly Dictionary<string, NamespaceInfo> namespacesByPrefix;
    readonly Dictionary<string, NamespaceInfo> namespacesByUri;
    readonly Dictionary<string, string> prefixToApi;
    readonly Dictionary<TypedQName, (string Name, string FullName)> classNames;
    readonly ILookup<QName, SchematronEntry> schematrons;
    readonly Dictionary<(QName Type, string), StronglyTypedElement> partLookup;
    readonly Dictionary<QName, (SchemaEnum, string)> enums;
    readonly Dictionary<string, Part> parts;
    readonly Dictionary<TypedQName, SchemaType> types;

    public OpenXmlGeneratorServices(OpenXmlGeneratorDataSource context)
    {
        prefixToApi = context.TypedNamespaces.ToDictionary(c => c.Prefix, c => c.Namespace);
        namespacesByPrefix = context.KnownNamespaces.ToDictionary(i => i.Prefix);
        namespacesByUri = context.KnownNamespaces.ToDictionary(i => i.Uri);
        classNames = context.TypedClasses.ToDictionary(_ => _.Name, _ => (_.ClassName, GetFullName(_)));
        schematrons = context.Schematrons.ToLookup(_ => _.Context);

        types = context.Namespaces
            .SelectMany(t => t.Types)
            .Where(t => !t.IsAbstract)
            .ToDictionary(t => t.Name);
        partLookup = context.TypedClasses
            .Where(n => n.PartClassName != null)
            .ToLookup(n => (n.Name.Type, n.Name.QName.Name))
            .Where(n => n.Count() == 1)
            .ToDictionary(n => n.Key, n => n.First());
        enums = context.Namespaces
            .SelectMany(d => d.Enums.Select(e => (e, GetNamespaceApi(d.TargetNamespace))))
            .ToDictionary(e => e.e.Type);
        parts = context.Parts
            .ToDictionary(p => p.Name);

        DataSource = context;
    }

    public Part GetPart(string name) => parts[name];

    public bool TryGetEnum(QName qname, out SchemaEnum @enum, out string ns)
    {
        if (enums.TryGetValue(qname, out var result))
        {
            @enum = result.Item1;
            ns = result.Item2;
            return true;
        }

        @enum = default!;
        ns = default!;
        return false;
    }

    public OpenXmlGeneratorDataSource DataSource { get; }

    public IEnumerable<SchematronEntry> GetSchematrons(QName qname)
    {
        if (qname.Prefix == "o")
        {
            qname = new("ovml", qname.Name);
        }

        return schematrons[qname];
    }

    public SchemaType FindType(TypedQName type) => types[type];

    public bool TryFindType(TypedQName type, [MaybeNullWhen(false)] out SchemaType schemaType) => types.TryGetValue(type, out schemaType) && schemaType is { };

    public bool TryGetPartClassName(QName? type, string? name, out (string Namespace, string Class) apiName)
    {
        if (type is not null && name is not null && partLookup.TryGetValue((type, name), out var result) && prefixToApi.TryGetValue(result.Name.QName.Prefix, out var ns))
        {
            apiName = (ns, result.ClassName);
            return true;
        }

        apiName = default!;
        return false;
    }

    public NamespaceInfo GetNamespaceInfo(string prefix) => namespacesByPrefix[prefix];

    public NamespaceInfo GetNamespaceInfoByUri(string uri) => namespacesByUri[uri];

    public string GetNamespaceApi(string uri) => prefixToApi[GetNamespaceInfoByUri(uri).Prefix];

    public string? GetNamespaceApiByPrefix(string prefix) => prefixToApi.TryGetValue(prefix, out var result) ? result : null;

    public string FindClassName(TypedQName name, bool fullyQualified = true)
    {
        var className = classNames[name];

        return fullyQualified ? className.FullName : className.Name;
    }

    string GetFullName(StronglyTypedElement element)
    {
        var name = element.Name;
        var prefix = string.IsNullOrEmpty(name.QName.Prefix) ? name.Type.Prefix : name.QName.Prefix;

        return $"{prefixToApi[prefix]}.{element.ClassName}";
    }
}
