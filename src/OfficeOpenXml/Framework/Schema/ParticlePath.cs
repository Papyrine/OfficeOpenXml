// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class ParticlePath : IComparable<ParticlePath>, IEquatable<ParticlePath>
{
    readonly ParticlePathItem[] values;

    public static ParticlePath Create(params ParticlePathItem[] values)
        => new(values);

    ParticlePath(ParticlePathItem[] values) => this.values = values;

    public ParticleType Type
    {
        get
        {
            if (values.Length == 0)
            {
                return ParticleType.Invalid;
            }
            else
            {
                return values[^1].Type;
            }
        }
    }

    public int CompareTo(ParticlePath? other)
        => CompareTo(other, true);

    public override string ToString()
        => string.Join(", ", (IEnumerable<ParticlePathItem>)values);

    int CompareTo(ParticlePath? other, bool isCompare)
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
            var (currentParticleType, currentIndex) = en.Current;
            var (otherParticleType, otherIndex) = on.Current;

            if (currentParticleType == ParticleType.Element && otherParticleType == ParticleType.Element)
            {
                return currentIndex.CompareTo(otherIndex);
            }
            else if (currentParticleType == ParticleType.Sequence && otherParticleType == ParticleType.Sequence)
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
                var compared = currentIndex.CompareTo(otherIndex);

                if (compared != 0)
                {
                    // When checking for compare, anything within an All is equivalent. For equality, it needs to be the same
                    return isCompare ? 0 : -1;
                }
            }
            else
            {
                return 0;
            }
        }

        return 0;
    }

    public bool IsSibling(ParticlePath? other)
      => Equals(other, values.Length - 1);

    public override bool Equals(object? obj)
    {
        if (obj is ParticlePath path)
        {
            return Equals(path);
        }

        return false;
    }

    /// <summary>
    /// Checks if two <see cref="ParticlePath"/> instances are the same. They may not have the exact same sequence, but if they are replaceable, then they are equal.
    /// </summary>
    /// <param name="other"></param>
    /// <returns></returns>
    public bool Equals(ParticlePath? other)
        => CompareTo(other, false) == 0;

    public override int GetHashCode()
        => HashCode.Combine(Type, values.Length);

    bool Equals(ParticlePath? other, int length)
    {
        if (other is null)
        {
            return false;
        }

        length = Math.Min(other.values.Length, length);

        for (var i = 0; i < length; i++)
        {
            if (!Equals(values[i], other.values[i]))
            {
                return false;
            }
        }

        return true;
    }

    struct Enumerator
    {
        readonly ParticlePathItem[] path;
        int idx;

        public Enumerator(ParticlePath path)
        {
            this.path = path.values;
            idx = -1;
        }

        public ParticlePathItem Current => path[idx];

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
