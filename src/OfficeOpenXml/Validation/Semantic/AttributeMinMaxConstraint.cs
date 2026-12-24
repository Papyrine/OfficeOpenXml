// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// One attribute value must no bigger than another's.
/// Attribute value should be number.
/// </summary>
class AttributeMinMaxConstraint : SemanticConstraint
{
    readonly string minAttributeLocalName;
    readonly string minAttributeNamesapce;
    readonly string maxAttributeLocalName;
    readonly string maxAttributeNamesapce;

    public AttributeMinMaxConstraint(string minAttributeNamespace, string minAttributeLocalName, string maxAttributeNamespace, string maxAttributeLocalName)
        : base(SemanticValidationLevel.Element) // TODO: add error message for this class
    {
        minAttributeNamesapce = minAttributeNamespace;
        this.minAttributeLocalName = minAttributeLocalName;
        maxAttributeNamesapce = maxAttributeNamespace;
        this.maxAttributeLocalName = maxAttributeLocalName;
    }

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        var minAttributeValue = element.GetAttributeValueEx(minAttributeLocalName, minAttributeNamesapce);

        // If value cannot be converted into double, that means attribute type is not correct.
        // That's the job of schema validation, semantic validation will do nothing to avoid throw duplicated error.
        if (!double.TryParse(minAttributeValue, out var minValue))
        {
            return null;
        }

        var maxAttributeValue = element.GetAttributeValueEx(maxAttributeLocalName, maxAttributeNamesapce);

        // If value cannot be converted into double, that means attribute type is not correct.
        // That's the job of schema validation, semantic validation will do nothing to avoid throw duplicated error.
        if (!double.TryParse(maxAttributeValue, out var maxValue))
        {
            return null;
        }

        if (minValue <= maxValue)
        {
            return null;
        }

        var errorId = string.Empty; // TODO: add error id
        var errorMessage = string.Empty; // TODO: add error message

        return new()
        {
            Id = errorId,
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = errorMessage,
        };
    }
}
