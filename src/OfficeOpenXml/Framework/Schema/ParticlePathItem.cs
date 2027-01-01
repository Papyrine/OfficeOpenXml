// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <param name="Type">The type of the particle with the children.</param>
/// <param name="Index">Which child of it the path goes to.</param>
/// <param name="Repeats">Whether the particle, and so each of its children, can be there many times.</param>
sealed record ParticlePathItem(ParticleType Type, byte Index, bool Repeats)
{
    public override string ToString() => $"({Type}:{Index})";

    public static ParticlePathItem Create(ParticleConstraint particle, byte index, bool repeats)
        => new(particle.ParticleType, index, repeats);
}
