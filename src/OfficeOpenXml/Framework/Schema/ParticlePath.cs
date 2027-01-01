// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class ParticlePath : IComparable<ParticlePath>
{
    readonly ParticlePathItem[] values;

    // Whether the element itself can repeat, without what is around it
    readonly bool repeats;

    public static ParticlePath Create(ParticlePathItem[] values, bool repeats)
        => new(values, repeats);

    ParticlePath(ParticlePathItem[] values, bool repeats)
    {
        this.values = values;
        this.repeats = repeats;
        ReplacesAny = FindReplacesAny();
    }

    /// <summary>
    /// Gets a value indicating whether there are elements that a new one replaces, of its own type or another.
    /// </summary>
    public bool ReplacesAny { get; }

    public override string ToString()
        => string.Join<ParticlePathItem>(", ", values);

    /// <summary>
    /// Gets whether a new element replaces one at the other path, because only one of the two can be there. That is the
    /// same element when it occurs once, or another one of the same choice when that occurs once.
    /// </summary>
    public bool Replaces(ParticlePath other)
    {
        for (var i = 0; i < values.Length && i < other.values.Length; i++)
        {
            var value = values[i];

            if (value.Repeats)
            {
                // Each can be in one of its own
                return false;
            }

            if (value.Index != other.values[i].Index)
            {
                return value.Type == ParticleType.Choice;
            }
        }

        return !repeats;
    }

    bool FindReplacesAny()
    {
        foreach (var value in values)
        {
            if (value.Repeats)
            {
                return false;
            }

            if (value.Type == ParticleType.Choice)
            {
                return true;
            }
        }

        return !repeats;
    }

    public int CompareTo(ParticlePath? other)
    {
        if (other is null)
        {
            // See https://docs.microsoft.com/en-us/dotnet/api/system.string.compareto
            return 1;
        }

        var en = new Enumerator(this);
        var on = new Enumerator(other);

        while (en.MoveNext() && on.MoveNext())
        {
            var (currentParticleType, currentIndex, _) = en.Current;
            var (otherParticleType, otherIndex, _) = on.Current;

            if (currentParticleType == ParticleType.Element && otherParticleType == ParticleType.Element)
            {
                return currentIndex.CompareTo(otherIndex);
            }

            if (currentParticleType == ParticleType.Sequence && otherParticleType == ParticleType.Sequence)
            {
                var compared = currentIndex.CompareTo(otherIndex);

                if (compared != 0)
                {
                    return compared;
                }
            }
            else if (currentParticleType == ParticleType.Choice && otherParticleType == ParticleType.Choice)
            {
                // If the two elements are at the same index within a choice, we want to continue down the path. If they are
                // different, we can end and say that we're at an equivalent point.
                if (currentIndex != otherIndex)
                {
                    return 0;
                }
            }
            else if (currentParticleType == ParticleType.All && otherParticleType == ParticleType.All)
            {
                // Anything within an All is equivalent
                if (currentIndex != otherIndex)
                {
                    return 0;
                }
            }
            else
            {
                return 0;
            }
        }

        return 0;
    }

    struct Enumerator(ParticlePath path)
    {
        readonly ParticlePathItem[] path = path.values;
        int idx = -1;

        public readonly ParticlePathItem Current => path[idx];

        public bool MoveNext()
        {
            if (idx + 1 < path.Length)
            {
                idx++;
                return true;
            }

            return false;
        }
    }
}
