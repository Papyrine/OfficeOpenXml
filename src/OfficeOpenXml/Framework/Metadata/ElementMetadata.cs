// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class ElementMetadata : IElementMetadata
{
    readonly Lazy<ElementFactoryCollection>? children;

    internal ElementMetadata(
        OpenXmlSchemaType type,
        ReadOnlyArray<AttributeMetadata> attributes,
        ReadOnlyArray<IValidator> validators,
        ReadOnlyArray<IValidator> constraints,
        FileFormatVersions version,
        CompiledParticle? particle,
        Lazy<ElementFactoryCollection> lookup)
    {
        Type = type;
        Attributes = attributes;
        Validators = validators;
        Constraints = constraints;
        Availability = version;
        Particle = particle;
        children = lookup;
    }

    internal ElementMetadata()
    {
    }

    public OpenXmlSchemaType Type { get; }

    public ReadOnlyArray<AttributeMetadata> Attributes { get; }

    public ElementFactoryCollection Children => children?.Value ?? ElementFactoryCollection.Empty;

    public ReadOnlyArray<IValidator> Validators { get; }

    public ReadOnlyArray<IValidator> Constraints { get; }

    public FileFormatVersions Availability { get; }

    public CompiledParticle? Particle { get; }

    public class Builder(IOpenXmlNamespaceResolver resolver) : ValidatorBuilder
    {
        static readonly Lazy<ElementFactoryCollection> lazy = new(() => ElementFactoryCollection.Empty, true);

        List<IMetadataBuilder<AttributeMetadata>>? attributes;
        List<ElementFactory>? children;
        List<IValidator>? constraints;
        OpenXmlSchemaType type;
        string[] lengths = [];

        /// <summary>
        /// Adds an attribute. The property is given by its name, and not as an expression such as <c>_ => _.Id</c>. An
        /// expression is compiled to code that builds a tree of objects, and there are thousands of attributes.
        /// </summary>
        public void AddAttribute<TSimpleType>(string name, string propertyName, Action<AttributeMetadata.Builder<TSimpleType>>? action = null)
            where TSimpleType : OpenXmlSimpleType, new()
        {
            var attribute = new AttributeMetadata.Builder<TSimpleType>(CreateQName(name), propertyName);

            action?.Invoke(attribute);

            Add(attribute);
        }

        /// <summary>
        /// Adds an attribute with one validator, which most of those with validators have. It doesn't need a delegate.
        /// </summary>
        public void AddAttribute<TSimpleType>(string name, string propertyName, IValidator validator)
            where TSimpleType : OpenXmlSimpleType, new()
        {
            var attribute = new AttributeMetadata.Builder<TSimpleType>(CreateQName(name), propertyName);

            attribute.AddValidator(validator);

            Add(attribute);
        }

        /// <summary>
        /// Lets attributes that were added as a whole number be a length with a unit, such as 72pt.
        /// </summary>
        public void AllowUnits(params string[] names) => lengths = [.. lengths, .. names];

        public void AddConstraint(SemanticConstraint constraint)
        {
            constraints ??= [];

            constraints.Add(constraint);
        }

        public CompositeParticle? Particle { get; set; }

        public OpenXmlQualifiedName CreateQName(string qname)
            => resolver.ParseQName(qname);

        public void SetSchema(in OpenXmlSchemaType type)
            => this.type = type;

        public void AddChild(in OpenXmlSchemaType type, Func<OpenXmlElement> activator)
        {
            children ??= [];

            children.Add(new(type, activator));
        }

        public FileFormatVersions Availability { get; set; } = FileFormatVersions.Office2007;

        public void Add(IMetadataBuilder<AttributeMetadata> builder)
        {
            attributes ??= [];

            attributes.Add(builder);
        }

        public ElementMetadata Build()
        {
            var lookup = children is null ? lazy : new(() => new(children), true);

            return new(type, BuildAttributes(), GetValidators(), constraints?.ToArray(), Availability, Particle.Compile(), lookup);
        }

        AttributeMetadata[]? BuildAttributes()
        {
            if (this.attributes is null)
            {
                return default;
            }

            var attributes = new AttributeMetadata[this.attributes.Count];

            for (var i = 0; i < attributes.Length; i++)
            {
                attributes[i] = this.attributes[i].Build();
            }

            foreach (var length in lengths)
            {
                attributes[AttributeCollection.IndexOf(attributes, CreateQName(length))].AllowsUnit = true;
            }

            return attributes;
        }
    }
}
