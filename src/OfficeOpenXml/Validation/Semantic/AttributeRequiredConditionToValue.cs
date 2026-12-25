// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 1.18 attribute is required if another attribute equals some value
/// </summary>
class AttributeRequiredConditionToValue(OpenXmlQualifiedName requiredAttribute, OpenXmlQualifiedName conditionAttribute, string value) : SemanticConstraint(SemanticValidationLevel.Element)
{
    readonly OpenXmlQualifiedName requiredAttribute = requiredAttribute;
    readonly OpenXmlQualifiedName conditionAttribute = conditionAttribute;

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, this.requiredAttribute, out var requiredAttribute))
        {
            return null;
        }

        if (requiredAttribute.Value is not null)
        {
            return null;
        }

        if (!TryFindAttribute(element, this.conditionAttribute, out var conditionAttribute))
        {
            return null;
        }

        if (conditionAttribute.Value is null)
        {
            return null;
        }

        if (AttributeValueEquals(conditionAttribute.Value, value, false))
        {
            return new()
            {
                Id = "Sem_AttributeRequiredConditionToValue",
                ErrorType = ValidationErrorType.Semantic,
                Node = element,
                Description = SR.Format(
                    ValidationResources.Sem_AttributeRequiredConditionToValue,
                    requiredAttribute.Property.QName,
                    conditionAttribute.Property.QName,
                    value),
            };
        }

        return null;
    }
}
