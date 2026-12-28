// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class CompiledParticle : IComparer<OpenXmlElement>
{
    readonly Lazy<LookupItem[]> lookup;

    public CompiledParticle(ParticleConstraint? particle)
    {
        Particle = particle;

        if (particle is null)
        {
            lookup = new(() => [], true);
        }
        else
        {
            lookup = new(() => ParticleCompiler.Compile(particle), true);
        }
    }

    public ReadOnlyArray<LookupItem> Lookup => lookup.Value;

    public ParticleConstraint? Particle { get; }

    public ParticlePath? Find(OpenXmlElement? obj)
        => obj is null ? null : Find(obj.Metadata.Type);

    public ParticlePath? Find(in OpenXmlSchemaType type)
    {
        // By reference, because an item and a type that can be null are larger than what is compared
        foreach (ref readonly var item in Lookup)
        {
            if (item.Type.Equals(type))
            {
                return item.Path;
            }
        }

        return null;
    }

    public int Compare(OpenXmlElement? x, OpenXmlElement? y)
    {
        var xPath = Find(x);
        var yPath = Find(y);

        if (xPath is null && yPath is null)
        {
            return 0;
        }

        if (xPath is null)
        {
            return -1;
        }

        if (yPath is null)
        {
            return 1;
        }

        return xPath.CompareTo(yPath);
    }
}
