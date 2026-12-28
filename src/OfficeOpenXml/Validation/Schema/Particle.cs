/// <summary>
/// Creates particles. The generated code has thousands of them, so the names are short, and a particle that occurs once
/// doesn't say so.
/// </summary>
/// <remarks>
/// <para>
/// A particle with children only has the overloads that the data needs. When a change to the data needs another one, the
/// generated code doesn't compile until it is added here.
/// </para>
/// <para>
/// The children aren't <c>params</c>. The trim analyzer goes through a new array twice, so for arrays inside arrays its
/// time doubles with every level, and with <c>params</c> a Release build didn't finish. It handles <c>[]</c> well.
/// </para>
/// </remarks>
static class Particle
{
    public static ElementParticle Element(in OpenXmlSchemaType type, int minOccurs = 1, int maxOccurs = 1, FileFormatVersions version = FileFormatVersions.Office2007)
        => new(type, minOccurs, maxOccurs, version);

    public static AnyParticle Any(int minOccurs = 1, int maxOccurs = 1, FileFormatVersions version = FileFormatVersions.Office2007)
        => new(minOccurs, maxOccurs, version);

    public static AnyParticle Any(XsdAny xsdAnyValue, int minOccurs = 1, int maxOccurs = 1, FileFormatVersions version = FileFormatVersions.Office2007)
        => new(xsdAnyValue, minOccurs, maxOccurs, version);

    public static CompositeParticle Sequence(ParticleConstraint[] children)
        => new(ParticleType.Sequence, 1, 1, children: children);

    public static CompositeParticle Sequence(int minOccurs, int maxOccurs, ParticleConstraint[] children)
        => new(ParticleType.Sequence, minOccurs, maxOccurs, children: children);

    public static CompositeParticle Sequence(int minOccurs, int maxOccurs, bool requireFilter, ParticleConstraint[] children)
        => new(ParticleType.Sequence, minOccurs, maxOccurs, requireFilter, children: children);

    public static CompositeParticle Choice(ParticleConstraint[] children)
        => new(ParticleType.Choice, 1, 1, children: children);

    public static CompositeParticle Choice(int minOccurs, int maxOccurs, ParticleConstraint[] children)
        => new(ParticleType.Choice, minOccurs, maxOccurs, children: children);

    public static CompositeParticle All(ParticleConstraint[] children)
        => new(ParticleType.All, 1, 1, children: children);

    public static CompositeParticle All(int minOccurs, int maxOccurs, ParticleConstraint[] children)
        => new(ParticleType.All, minOccurs, maxOccurs, children: children);

    public static CompositeParticle Group(ParticleConstraint[] children)
        => new(ParticleType.Group, 1, 1, children: children);

    public static CompositeParticle Group(int minOccurs, int maxOccurs, ParticleConstraint[] children)
        => new(ParticleType.Group, minOccurs, maxOccurs, children: children);

    public static CompositeParticle Group(int minOccurs, int maxOccurs, FileFormatVersions version, ParticleConstraint[] children)
        => new(ParticleType.Group, minOccurs, maxOccurs, version: version, children: children);
}
