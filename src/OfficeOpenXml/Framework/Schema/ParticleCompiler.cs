// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class ParticleCompiler
{
    readonly Stack<ParticlePathItem> values = new(4);
    readonly List<LookupItem> path = [];

    public static LookupItem[] Compile(ParticleConstraint particle)
    {
        var instance = new ParticleCompiler();
        instance.Visit(particle, particle.CanOccursMoreThanOne);

        var result = new LookupItem[instance.path.Count];
        instance.path.CopyTo(result);

        return result;
    }

    /// <param name="particle">The particle to find the elements in.</param>
    /// <param name="repeats">Whether the particle, or a group around it, can occur many times.</param>
    void Visit(ParticleConstraint particle, bool repeats)
    {
        switch (particle)
        {
            case ElementParticle element:
                {
                    Visit(element, repeats);
                    break;
                }

            case CompositeParticle { ParticleType: ParticleType.Any }:
                {
                    throw new NotSupportedException(ExceptionMessages.AnyParticleTypeNotSupported);
                }

            case CompositeParticle composite:
                {
                    VisitComposite(composite, repeats);
                    break;
                }
        }
    }

    void Visit(ElementParticle element, bool repeats)
    {
        var newValues = new ParticlePathItem[values.Count];
        values.CopyTo(newValues, 0);
        Array.Reverse(newValues);

        var particlePath = ParticlePath.Create(newValues, repeats);

        path.Add(new(element.Type, particlePath));
    }

    void VisitComposite(CompositeParticle seq, bool repeats)
    {
        // The data has the properties of a run in a sequence that can repeat, for a text in a cell and for what they were
        // before a tracked change. Each property still only makes sense once.
        if (seq is { ParticleType: ParticleType.Sequence, ChildrenParticles.Length: > 1 })
        {
            repeats = false;
        }

        var stack = new Stack<(ParticleConstraint Particle, bool Repeats)>(seq.ChildrenParticles.Reverse().Select(_ => (_, _.CanOccursMoreThanOne)));
        byte count = 0;

        while (stack.Count > 0)
        {
            var (item, itemRepeats) = stack.Pop();

            if (item.ParticleType == ParticleType.Group && item is CompositeParticle group)
            {
                foreach (var child in group.ChildrenParticles)
                {
                    stack.Push((child, itemRepeats || child.CanOccursMoreThanOne));
                }
            }
            else
            {
                values.Push(ParticlePathItem.Create(seq, count, repeats));
                count++;
                Visit(item, itemRepeats);
                values.Pop();
            }
        }
    }
}
