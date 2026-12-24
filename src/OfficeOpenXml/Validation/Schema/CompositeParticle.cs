// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

/// <summary>
/// Particle constraint for sequence, choice, all, and group.
/// </summary>
[DebuggerDisplay("ParticleType={ParticleType}")]
class CompositeParticle : ParticleConstraint
{
    IParticleValidator? particleValidator;

    /// <summary>
    /// Initializes a new instance of the CompositeParticle.
    /// </summary>
    public CompositeParticle(ParticleType particleType, int minOccurs, int maxOccurs, bool requireFilter = false, FileFormatVersions version = FileFormatVersions.Office2007, in ReadOnlyArray<ParticleConstraint> children = default)
        : base(particleType, minOccurs, maxOccurs, version)
    {
        ChildrenParticles = children;
        RequireFilter = requireFilter;
    }

    /// <summary>
    /// Gets the children particles.
    /// </summary>
    public ReadOnlyArray<ParticleConstraint> ChildrenParticles { get; }

    public bool RequireFilter { get; }

    public override ParticleConstraint? Build(FileFormatVersions version)
    {
        if (!version.AtLeast(Version))
        {
            return null;
        }

        var builder = new Builder(ParticleType, MinOccurs, MaxOccurs, requireFilter: RequireFilter, Version, filterVersion: true);

        foreach (var child in ChildrenParticles)
        {
            builder.Add(child.Build(version));
        }

        // We can potentially limit creation of a clone to times when it is required; ie, when there
        // is a version specific particle.
        return builder;
    }

    /// <inheritdoc/>
    internal override IParticleValidator ParticleValidator
    {
        get
        {
            particleValidator ??= CreateParticleValidator();

            return particleValidator;
        }
    }

    ParticleValidator CreateParticleValidator()
        => ParticleType switch
        {
            ParticleType.All => new AllParticleValidator(this),
            ParticleType.Choice => new ChoiceParticleValidator(this),
            ParticleType.Sequence => new SequenceParticleValidator(this),
            ParticleType.Group => new GroupParticleValidator(this),
            _ => throw new InvalidOperationException(),
        };

    public override bool Equals(object? obj)
    {
        if (ReferenceEquals(this, obj))
        {
            return true;
        }

        if (obj is CompositeParticle other)
        {
            if (!base.Equals(obj))
            {
                return false;
            }

            if (ChildrenParticles.Length != other.ChildrenParticles.Length)
            {
                return false;
            }

            for (var i = 0; i < ChildrenParticles.Length; i++)
            {
                if (!ChildrenParticles[i].Equals(other.ChildrenParticles[i]))
                {
                    return false;
                }
            }

            return true;
        }

        return false;
    }

    public override int GetHashCode() => HashCode.Combine(base.GetHashCode(), ChildrenParticles.Length);

    public struct Builder : IEnumerable<ParticleConstraint>
    {
        readonly ParticleType particleType;
        readonly int minOccurs;
        readonly int maxOccurs;
        readonly bool requireFilter;
        readonly FileFormatVersions version;
        readonly bool filterVersion;

        List<ParticleConstraint>? children;

        public Builder(ParticleType particleType, int minOccurs, int maxOccurs, bool requireFilter = false, FileFormatVersions version = FileFormatVersions.Office2007, bool filterVersion = false)
        {
            this.particleType = particleType;
            this.minOccurs = minOccurs;
            this.maxOccurs = maxOccurs;
            this.requireFilter = requireFilter;
            this.version = version;
            this.filterVersion = filterVersion;

            children = null;
        }

        public void Add(ParticleConstraint? constraint)
        {
            if (constraint is null)
            {
                return;
            }
            else if (children is null)
            {
                children = [];
            }
            else if (filterVersion)
            {
                for (var i = 0; i < children.Count; i++)
                {
                    var other = children[i];

                    if (Equals(other, constraint) && constraint.Version > other.Version)
                    {
                        children.RemoveAt(i);
                        i--;
                    }
                }
            }

            children.Add(constraint);
        }

        public IEnumerator<ParticleConstraint> GetEnumerator() => children?.GetEnumerator() ?? Enumerable.Empty<ParticleConstraint>().GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        public CompositeParticle Build()
            => new(particleType, minOccurs, maxOccurs, requireFilter, version, children?.ToArray());

        public static implicit operator CompositeParticle(Builder builder)
            => builder.Build();

        public static implicit operator ParticleConstraint(Builder builder)
            => builder.Build();

        bool Equals(ParticleConstraint constraint1, ParticleConstraint constraint2)
        {
            if (constraint1 is ElementParticle element1 && constraint2 is ElementParticle element2)
            {
                return element1.Type == element2.Type;
            }
            else if (requireFilter && constraint1.ParticleType == ParticleType.Group && constraint2.ParticleType == ParticleType.Group)
            {
                return true;
            }

            return false;
        }
    }
}
