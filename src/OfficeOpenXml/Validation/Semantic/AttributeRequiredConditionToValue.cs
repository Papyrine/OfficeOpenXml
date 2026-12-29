// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// 1.18 attribute is required if another attribute equals some value
/// </summary>
class AttributeRequiredConditionToValue(OpenXmlQualifiedName requiredAttribute, OpenXmlQualifiedName conditionAttribute, string value) : SemanticConstraint(SemanticValidationLevel.Element)
{
    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, requiredAttribute, out var requiredEntry))
        {
            return null;
        }

        if (requiredEntry.Value is not null)
        {
            return null;
        }

        if (!TryFindAttribute(element, conditionAttribute, out var condition))
        {
            return null;
        }

        if (condition.Value is null)
        {
            return null;
        }

        if (AttributeValueEquals(condition.Value, value, false))
        {
            return new()
            {
                Id = "Sem_AttributeRequiredConditionToValue",
                ErrorType = ValidationErrorType.Semantic,
                Node = element,
                Description = SR.Format(
                    ValidationResources.Sem_AttributeRequiredConditionToValue,
                    requiredEntry.Property.QName,
                    condition.Property.QName,
                    value),
            };
        }

        return null;
    }
}
