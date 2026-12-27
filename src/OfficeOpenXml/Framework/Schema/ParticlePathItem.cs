// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

sealed record ParticlePathItem(ParticleType Type, byte Index)
{
    public override string ToString() => $"({Type}:{Index})";

    public static ParticlePathItem Create(ParticleConstraint particle, byte index)
        => new(particle.ParticleType, index);
}
