// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// 1.17 value of one attribute must be less than or equal another's
/// </summary>
class AttributeValueLessEqualToAnother(OpenXmlQualifiedName attribute, OpenXmlQualifiedName otherAttribute, bool canEqual) : SemanticConstraint(SemanticValidationLevel.Element)
{
    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, attribute, out var entry))
        {
            return null;
        }

        if (entry.Value is null)
        {
            return null;
        }

        if (!GetAttrNumVal(entry.Value, out var val))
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
                entry.Property.QName,
                entry.Value.InnerText,
                other.Property.QName,
                other.Value.InnerText),
        };
    }
}
