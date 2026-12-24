// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq.Expressions;
using OfficeOpenXml;

class ElementMetadata : IElementMetadata
{
    public static readonly ElementMetadata None = new();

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

    public class Builder : ValidatorBuilder
    {
        static readonly Lazy<ElementFactoryCollection> lazy = new(() => ElementFactoryCollection.Empty, true);

        readonly IOpenXmlNamespaceResolver resolver;

        List<IMetadataBuilder<AttributeMetadata>>? attributes;
        List<ElementFactory>? children;
        List<IValidator>? constraints;
        OpenXmlSchemaType type;

        public Builder(IOpenXmlNamespaceResolver resolver) => this.resolver = resolver;

        public Builder<TElement> AddElement<TElement>()
            where TElement : OpenXmlElement => new(this);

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

            return attributes;
        }
    }

    public class Builder<TElement> : ValidatorBuilder
      where TElement : OpenXmlElement
    {
        readonly Builder builder;

        public Builder(Builder builder) => this.builder = builder;

        public Builder<TElement> AddAttribute<TSimpleType>(string name, Expression<Func<TElement, TSimpleType?>> expression, Action<AttributeMetadata.Builder<TSimpleType>>? action = null)
            where TSimpleType : OpenXmlSimpleType, new()
        {
            if (expression.Body is MemberExpression member)
            {
                var qname = this.builder.CreateQName(name);
                var builder = new AttributeMetadata.Builder<TSimpleType>(qname, member.Member.Name);

                action?.Invoke(builder);

                this.builder.Add(builder);

                return this;
            }
            else
            {
                throw new InvalidOperationException();
            }
        }
    }
}
