// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class Particle
{
    static readonly IReadOnlyList<ParticleVersion> defaultOccurs =
    [
        new()
        {
            Max = 1,
            Min = 1
        },
    ];

    public bool RequireFilter { get; init; }

    public TypedQName? Name { get; init; }

    public ParticleType Kind { get; init; }

    public string? Namespace { get; init; }

    public IReadOnlyList<ParticleVersion> Occurs { get; init; } = defaultOccurs;

    public OfficeVersion InitialVersion { get; init; }

    public IReadOnlyList<Particle> Items { get; init; } = [];
}
