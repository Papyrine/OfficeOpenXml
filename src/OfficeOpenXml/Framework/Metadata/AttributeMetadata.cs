// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

abstract class AttributeMetadata
{
    public XmlQualifiedName TypeName => Validators.GetSimpleTypeQualifiedName(Type);

    public abstract string PropertyName { get; }

    public abstract OpenXmlQualifiedName QName { get; }

    public abstract ReadOnlyArray<IValidator> Validators { get; }

    public abstract OpenXmlSimpleType CreateNew();

    public abstract Type Type { get; }

    public class Builder<TSimpleType>(in OpenXmlQualifiedName qname, string propertyName) : ValidatorBuilder, IMetadataBuilder<AttributeMetadata>
        where TSimpleType : OpenXmlSimpleType, new()
    {
        static readonly IValidator defaultValidator = GetDefaultValidator();

        public void AddUnion(Action<Builder<TSimpleType>> action)
        {
            var union = new Builder<TSimpleType>(QName, PropertyName);

            action(union);

            AddValidator(new UnionValidator(union.GetValidators(), 0));
        }

        public OpenXmlQualifiedName QName { get; } = qname;

        public string PropertyName { get; } = propertyName;

        AttributeMetadata IMetadataBuilder<AttributeMetadata>.Build()
        {
            AddValidator(defaultValidator);

            return new AttributeInfo(QName, PropertyName, GetValidators());
        }

        static IValidator GetDefaultValidator()
        {
            var instance = new TSimpleType();

            if (instance is StringValue)
            {
                return StringValidator.Instance;
            }
            else if (instance.IsEnum || instance is OnOffValue || instance is TrueFalseBlankValue)
            {
                return EnumValidator.Instance;
            }
            else if (instance is IEnumerable)
            {
                return ListValidator.Instance;
            }
            else
            {
                return NumberValidator.Instance;
            }
        }

        [DebuggerDisplay("{PropertyName,nq}")]
        class AttributeInfo(in OpenXmlQualifiedName qname, string propertyName, IValidator[] validators) : AttributeMetadata
        {
            public override string PropertyName { get; } = propertyName;

            public override OpenXmlQualifiedName QName { get; } = qname;

            public override ReadOnlyArray<IValidator> Validators { get; } = validators;

            public override Type Type => typeof(TSimpleType);

            public override OpenXmlSimpleType CreateNew() => new TSimpleType();
        }
    }
}
