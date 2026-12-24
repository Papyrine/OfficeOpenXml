// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 1.17 value of one attribute must be less than or equal another's
/// </summary>
class AttributeValueLessEqualToAnother : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly OpenXmlQualifiedName otherAttribute;
    readonly bool canEqual;

    public AttributeValueLessEqualToAnother(OpenXmlQualifiedName attribute, OpenXmlQualifiedName otherAttribute, bool canEqual)
        : base(SemanticValidationLevel.Element)
    {
        this.attribute = attribute;
        this.otherAttribute = otherAttribute;
        this.canEqual = canEqual;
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

        if (attribute.Value is null)
        {
            return null;
        }

        if (!GetAttrNumVal(attribute.Value, out var val))
        {
            return null;
        }

        if (!TryFindAttribute(element, otherAttribute, out var other))
        {
            return null;
        }

        if (other.Value is null)
        {
            return null;
        }

        if (!GetAttrNumVal(other.Value, out var otherVal))
        {
            return null;
        }

        if ((val < otherVal && !canEqual) || (val <= otherVal && canEqual))
        {
            return null;
        }

        var format = canEqual ? ValidationResources.Sem_AttributeValueLessEqualToAnother : ValidationResources.Sem_AttributeValueLessEqualToAnotherEx;

        return new()
        {
            Id = "Sem_AttributeValueLessEqualToAnother",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = SR.Format(
                format,
                attribute.Property.QName,
                attribute.Value.InnerText,
                other.Property.QName,
                other.Value.InnerText),
        };
    }
}
