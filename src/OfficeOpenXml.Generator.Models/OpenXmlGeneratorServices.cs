// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

namespace OfficeOpenXml.Generator;

public class OpenXmlGeneratorServices
{
    readonly Dictionary<string, NamespaceInfo> _namespacesByPrefix;
    readonly Dictionary<string, NamespaceInfo> _namespacesByUri;
    readonly Dictionary<string, string> _prefixToApi;
    readonly Dictionary<TypedQName, (string Name, string FullName)> _classNames;
    readonly ILookup<QName, SchematronEntry> _schematrons;
    readonly Dictionary<(QName Type, string), StronglyTypedElement> _partLookup;
    readonly Dictionary<QName, (SchemaEnum, string)> _enums;
    readonly Dictionary<string, Part> _parts;
    readonly Dictionary<TypedQName, SchemaType> _types;

    public OpenXmlGeneratorServices(OpenXmlGeneratorDataSource context)
    {
        _prefixToApi = context.TypedNamespaces.ToDictionary(c => c.Prefix, c => c.Namespace);
        _namespacesByPrefix = context.KnownNamespaces.ToDictionary(i => i.Prefix);
        _namespacesByUri = context.KnownNamespaces.ToDictionary(i => i.Uri);
        _classNames = context.TypedClasses.ToDictionary(_ => _.Name, _ => (_.ClassName, GetFullName(_)));
        _schematrons = context.Schematrons.ToLookup(_ => _.Context);

        _types = context.Namespaces
            .SelectMany(t => t.Types)
            .Where(t => !t.IsAbstract)
            .ToDictionary(t => t.Name);
        _partLookup = context.TypedClasses
            .Where(n => n.PartClassName != null)
            .ToLookup(n => (n.Name.Type, n.Name.QName.Name!))
            .Where(n => n.Count() == 1)
            .ToDictionary(n => n.Key, n => n.First());
        _enums = context.Namespaces
            .SelectMany(d => d.Enums.Select(e => (e, GetNamespaceApi(d.TargetNamespace))))
            .ToDictionary(e => e.e.Type);
        _parts = context.Parts
            .ToDictionary(p => p.Name);

        DataSource = context;
    }

    public Part GetPart(string name) => _parts[name];

    public bool TryGetEnum(QName qname, out SchemaEnum @enum, out string ns)
    {
        if (_enums.TryGetValue(qname, out var result))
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

        return _schematrons[qname];
    }

    public SchemaType FindType(TypedQName type) => _types[type];

    public bool TryFindType(TypedQName type, [MaybeNullWhen(false)] out SchemaType schemaType) => _types.TryGetValue(type, out schemaType) && schemaType is { };

    public bool TryGetPartClassName(QName? type, string name, out (string Namespace, string Class) apiName)
    {
        if (type is not null && _partLookup.TryGetValue((type, name), out var result) && _prefixToApi.TryGetValue(result.Name.QName.Prefix, out var ns))
        {
            apiName = (ns, result.ClassName);
            return true;
        }

        apiName = default!;
        return false;
    }

    public NamespaceInfo GetNamespaceInfo(string prefix) => _namespacesByPrefix[prefix];

    public NamespaceInfo GetNamespaceInfoByUri(string uri) => _namespacesByUri[uri];

    public string GetNamespaceApi(string uri) => _prefixToApi[GetNamespaceInfoByUri(uri).Prefix];

    public string? GetNamespaceApiByPrefix(string prefix) => _prefixToApi.TryGetValue(prefix, out var result) ? result : null;

    public string FindClassName(TypedQName name, bool fullyQualified = true)
    {
        var className = _classNames[name];

        return fullyQualified ? className.FullName : className.Name;
    }

    string GetFullName(StronglyTypedElement element)
    {
        var name = element.Name;
        var prefix = string.IsNullOrEmpty(name.QName.Prefix) ? name.Type.Prefix : name.QName.Prefix;

        return $"{_prefixToApi[prefix]}.{element.ClassName}";
    }
}
