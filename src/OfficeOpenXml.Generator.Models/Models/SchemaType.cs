// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaType
{
    public required TypedQName Name { get; init; }

    public required string Summary { get; init; }

    public bool IsPart => !string.IsNullOrEmpty(Part);

    public bool IsRootElement => IsPart || BaseClass == "OpenXmlPartRootElement" || BaseClass == "OpenXmlPartRootElement";

    public string? Part { get; init; }

    public ParticleOrderType CompositeType { get; init; }

    public required string BaseClass { get; init; }

    public bool IsAbstract { get; init; }

    public bool IsDerived { get; init; }

    public bool IsLeafText { get; init; }

    public bool IsLeafElement { get; init; }

    public OfficeVersion Version { get; init; }

    public IEnumerable<SchemaAttribute> Attributes { get; init; } = [];

    public IEnumerable<SchemaElement> Children { get; init; } = [];

    public IEnumerable<TypedQName> AdditionalElements { get; init; } = [];

    public IEnumerable<TypedQName> KnownChildren => field ??=
    [
        .. Elements
            .Select(e => e.Name!)
            .Concat(AdditionalElements)
            .Distinct()
            .OrderBy(e => e.Type.Prefix, StringComparer.Ordinal)
            .ThenBy(e => e.Type.Name, StringComparer.Ordinal)
    ];

    public IEnumerable<Particle> Elements
    {
        get
        {
            var result = new List<Particle>();
            Fill(Particle, result);
            return result;

            static void Fill(Particle? p, List<Particle> list)
            {
                if (p is null)
                {
                    return;
                }

                foreach (var item in p.Items)
                {
                    if (item.Kind == ParticleType.Element)
                    {
                        list.Add(item);
                    }

                    Fill(item, list);
                }
            }
        }
    }

    public IEnumerable<Validator> Validators { get; init; } = [];

    public Particle? Particle { get; set; }
}
