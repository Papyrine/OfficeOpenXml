// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Concurrent;
using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

namespace OfficeOpenXml.Generator;

public class OpenXmlGeneratorServices
{
    // Hand-written members of the element classes that have the name of a generated class. Inside an element the name
    // means the member, so the class is written with its namespace. The generator can't see hand-written code: a name
    // that is missing here shows as an error in the generated code, such as CS0119 for the Annotation method.
    static readonly HashSet<string> handWrittenMembers = new(StringComparer.Ordinal)
    {
        "Annotation",
    };

    readonly Dictionary<string, NamespaceInfo> namespacesByPrefix;
    readonly Dictionary<string, NamespaceInfo> namespacesByUri;
    readonly Dictionary<string, string> prefixToApi;
    readonly Dictionary<TypedQName, (string Name, string FullName)> classNames;
    readonly ILookup<QName, SchematronEntry> schematrons;
    readonly Dictionary<(QName Type, string), StronglyTypedElement> partLookup;
    readonly Dictionary<QName, (SchemaEnum, string)> enums;
    readonly Dictionary<string, Part> parts;
    readonly Dictionary<TypedQName, SchemaType> types;
    readonly Dictionary<SchemaType, string> targetNamespaces;
    readonly ILookup<string, SchemaType> typesByClassName;
    readonly ConcurrentDictionary<SchemaType, Dictionary<string, string>> members = new();

    public OpenXmlGeneratorServices(OpenXmlGeneratorDataSource context)
    {
        prefixToApi = context.TypedNamespaces.ToDictionary(_ => _.Prefix, _ => _.Namespace);
        namespacesByPrefix = context.KnownNamespaces.ToDictionary(_ => _.Prefix);
        namespacesByUri = context.KnownNamespaces.ToDictionary(_ => _.Uri);
        classNames = context.TypedClasses.ToDictionary(_ => _.Name, _ => (_.ClassName, GetFullName(_)));
        schematrons = context.Schematrons.ToLookup(_ => _.Context);

        targetNamespaces = context.Namespaces
            .SelectMany(_ => _.Types.Select(type => (type, _.TargetNamespace)))
            .ToDictionary(_ => _.type, _ => _.TargetNamespace);

        // Abstract types too, which FindType leaves out
        typesByClassName = targetNamespaces.Keys
            .Where(_ => classNames.ContainsKey(_.Name))
            .ToLookup(_ => classNames[_.Name].Name, StringComparer.Ordinal);

        types = context.Namespaces
            .SelectMany(_ => _.Types)
            .Where(_ => !_.IsAbstract)
            .ToDictionary(_ => _.Name);
        partLookup = context.TypedClasses
            .Where(_ => _.PartClassName != null)
            .ToLookup(_ => (_.Name.Type, _.Name.QName.Name))
            .Where(_ => _.Count() == 1)
            .ToDictionary(_ => _.Key, _ => _.First());
        enums = context.Namespaces
            .SelectMany(_ => _.Enums.Select(e => (e, GetNamespaceApi(_.TargetNamespace))))
            .ToDictionary(_ => _.e.Type);
        parts = context.Parts
            .ToDictionary(_ => _.Name);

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

        apiName = default;
        return false;
    }

    public NamespaceInfo GetNamespaceInfo(string prefix) => namespacesByPrefix[prefix];

    public NamespaceInfo GetNamespaceInfoByUri(string uri) => namespacesByUri[uri];

    public string GetNamespaceApi(string uri) => prefixToApi[GetNamespaceInfoByUri(uri).Prefix];

    public string? GetNamespaceApiByPrefix(string prefix) => prefixToApi.GetValueOrDefault(prefix);

    public string FindClassName(TypedQName name, bool fullyQualified = true)
    {
        var className = classNames[name];

        return fullyQualified ? className.FullName : className.Name;
    }

    /// <summary>
    /// The name of a class as it is written inside another class: without the namespace when both are in the same
    /// one, and nothing in the other class hides the name.
    /// </summary>
    public string FindClassName(TypedQName name, SchemaType within, bool inCref = false)
    {
        var className = classNames[name];

        if (NeedsNamespace(className.Name, className.FullName, within, inCref))
        {
            return className.FullName;
        }

        return className.Name;
    }

    /// <summary>
    /// A type such as EnumValue&lt;Sample.Main.AlignValues&gt; as it is written inside a class: without the namespace
    /// of the enum, when that is the namespace of the class.
    /// </summary>
    public string ShortenTypeArgument(string type, SchemaType within)
    {
        // The innermost argument, for a list of enums
        var start = type.LastIndexOf('<') + 1;

        if (start == 0)
        {
            return type;
        }

        var end = type.IndexOf('>', start);
        var dot = type.LastIndexOf('.', end - 1, end - start);

        if (dot < 0 ||
            NeedsNamespace(type[(dot + 1)..end], type[start..end], within, inCref: false))
        {
            return type;
        }

        return type.Remove(start, dot + 1 - start);
    }

    bool NeedsNamespace(string name, string fullName, SchemaType within, bool inCref)
    {
        var ns = GetNamespaceApi(targetNamespaces[within]);

        // The full name is a namespace, a dot and the name
        if (fullName.Length != ns.Length + 1 + name.Length ||
            !fullName.StartsWith(ns, StringComparison.Ordinal))
        {
            return true;
        }

        if (handWrittenMembers.Contains(name))
        {
            return true;
        }

        if (!members.GetOrAdd(within, FindMembers).TryGetValue(name, out var propertyOf))
        {
            return false;
        }

        // In code, a name means the class as well as a property that has that class, so only other members hide the
        // class. In a cref it means the property.
        return inCref || propertyOf != fullName;
    }

    // The members that the generator writes in a class and in its base classes. A property for a child element has the
    // full name of its class, and anything else has an empty string.
    Dictionary<string, string> FindMembers(SchemaType type)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);

        AddMembers(type, result, []);

        return result;
    }

    void AddMembers(SchemaType type, Dictionary<string, string> result, HashSet<SchemaType> seen)
    {
        if (!seen.Add(type))
        {
            return;
        }

        foreach (var attribute in type.Attributes)
        {
            result[attribute.PropertyName] = string.Empty;
        }

        // As in WriteType, which writes no properties for the children of the other types
        if (!(type.IsDerived || type.CompositeType == ParticleOrderType.Other))
        {
            foreach (var child in type.Children)
            {
                if (child.PropertyName is not {Length: > 0} name)
                {
                    continue;
                }

                var fullName = classNames[child.Name].FullName;

                if (result.TryGetValue(name, out var existing) && existing != fullName)
                {
                    fullName = string.Empty;
                }

                result[name] = fullName;
            }
        }

        // The root element of a part has a property for the part and methods to load and save it, and its base class
        // isn't a generated one
        if (type.IsPart)
        {
            result[type.Part!] = string.Empty;
            result["Load"] = string.Empty;
            result["Save"] = string.Empty;

            return;
        }

        // The data only has the name of the base class, which classes in several namespaces can have. All of them
        // count, because a member too many only costs a namespace that wasn't needed.
        foreach (var baseType in typesByClassName[type.BaseClass])
        {
            AddMembers(baseType, result, seen);
        }
    }

    string GetFullName(StronglyTypedElement element)
    {
        var name = element.Name;
        var prefix = string.IsNullOrEmpty(name.QName.Prefix) ? name.Type.Prefix : name.QName.Prefix;

        return $"{prefixToApi[prefix]}.{element.ClassName}";
    }
}
