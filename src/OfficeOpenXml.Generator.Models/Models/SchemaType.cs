// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaType
{
    public required TypedQName Name { get; set; }

    public required string Summary { get; init; }

    public bool IsPart => !string.IsNullOrEmpty(Part);

    public bool IsRootElement => IsPart || BaseClass == "OpenXmlPartRootElement" || BaseClass == "OpenXmlPartRootElement";

    public string? Part { get; init; }

    public ParticleOrderType CompositeType { get; set; }

    public required string BaseClass { get; set; }

    public bool IsAbstract { get; init; }

    public bool IsDerived { get; init; }

    public bool IsLeafText { get; init; }

    public bool IsLeafElement { get; set; }

    public OfficeVersion Version { get; init; }

    public IReadOnlyList<SchemaAttribute> Attributes { get; init; } = [];

    /// <summary>
    /// Attributes that are a whole number of twips, and that can also be a length with a unit. The data doesn't have this.
    /// </summary>
    public IReadOnlyList<QName> Lengths { get; set; } = [];

    public IReadOnlyList<SchemaElement> Children { get; set; } = [];

    public IReadOnlyList<TypedQName> AdditionalElements { get; set; } = [];

    public IReadOnlyList<TypedQName> KnownChildren => field ??=
    [
        .. Elements
            .Select(_ => _.Name!)
            .Concat(AdditionalElements)
            .Distinct()
            .OrderBy(_ => _.Type.Prefix, StringComparer.Ordinal)
            .ThenBy(_ => _.Type.Name, StringComparer.Ordinal)
    ];

    public IReadOnlyList<Particle> Elements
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

    public IReadOnlyList<Validator> Validators { get; init; } = [];

    public Particle? Particle { get; set; }
}
