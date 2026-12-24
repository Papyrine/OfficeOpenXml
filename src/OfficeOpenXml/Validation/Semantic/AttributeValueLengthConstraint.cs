// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 1.12 Attribute value length must be in specified range.
/// </summary>
class AttributeValueLengthConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly int minLength;
    readonly int maxLength;

    public AttributeValueLengthConstraint(OpenXmlQualifiedName attribute, int minLength, int maxLength)
        : base(SemanticValidationLevel.Element)
    {
        Debug.Assert(minLength >= 0);
        Debug.Assert(maxLength >= 0);
        Debug.Assert(maxLength >= minLength);

        this.attribute = attribute;
        this.maxLength = maxLength;
        this.minLength = minLength;
    }

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, this.attribute, out var attribute))
        {
            return null;
        }

        // if the attribute is omitted, semantic validation will do nothing
        if (attribute.Value is null)
        {
            return null;
        }

        var attributeValue = attribute.Value.InnerText ?? string.Empty;
        var subMsg = default(string);

        if (attributeValue.Length < minLength)
        {
            subMsg = SR.Format(ValidationResources.Sem_MinLengthConstraintFailed, minLength);
        }
        else if (attributeValue.Length > maxLength)
        {
            subMsg = SR.Format(ValidationResources.Sem_MaxLengthConstraintFailed, maxLength);
        }

        if (subMsg is null)
        {
            return null;
        }

        return new()
        {
            Id = "Sem_AttributeValueDataTypeDetailed",
            ErrorType = ValidationErrorType.Schema,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_AttributeValueDataTypeDetailed,
                attribute.Property.QName,
                attributeValue,
                subMsg),
        };
    }
}
