// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 1.19 attribute should be of some value if another attribute is of some value
/// </summary>
class AttributeValueConditionToAnother : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly OpenXmlQualifiedName conditionAttribute;
    readonly string[] values;
    readonly string[] otherValues;

    public AttributeValueConditionToAnother(OpenXmlQualifiedName attribute, OpenXmlQualifiedName conditionAttribute, string[] values, string[] otherValues)
        : base(SemanticValidationLevel.Element)
    {
        this.attribute = attribute;
        this.conditionAttribute = conditionAttribute;
        this.values = values;
        this.otherValues = otherValues;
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

        foreach (var value in values)
        {
            if (AttributeValueEquals(attribute.Value, value, false))
            {
                return null;
            }
        }

        if (!TryFindAttribute(element, this.conditionAttribute, out var conditionAttribute))
        {
            return null;
        }

        if (conditionAttribute.Value is null)
        {
            return null;
        }

        foreach (var value in otherValues)
        {
            if (AttributeValueEquals(conditionAttribute.Value, value, false))
            {
                var sb = new StringBuilder();
                sb.Append('\'').Append(values[0]).Append('\'');
                if (values.Length > 1)
                {
                    for (var i = 1; i < values.Length - 1; i++)
                    {
                        sb.Append(", '").Append(values[i]).Append('\'');
                    }

                    sb.Append(" or '").Append(values[values.Length - 1]).Append('\'');
                }

                var attributeValueString = sb.ToString();

                var otherSb = new StringBuilder();
                otherSb.Append('\'').Append(otherValues[0]).Append('\'');
                if (otherValues.Length > 1)
                {
                    for (var i = 1; i < otherValues.Length - 1; i++)
                    {
                        otherSb.Append(", '").Append(otherValues[i]).Append('\'');
                    }

                    otherSb.Append(" or '").Append(otherValues[otherValues.Length - 1]).Append('\'');
                }

                var otherAttributeValueString = otherSb.ToString();

                return new()
                {
                    Id = "Sem_AttributeValueConditionToAnother",
                    ErrorType = ValidationErrorType.Semantic,
                    Node = element,
                    Description = SR.Format(
                        ValidationResources.Sem_AttributeValueConditionToAnother,
                        attribute.Property.QName, attributeValueString,
                        conditionAttribute.Property.QName, otherAttributeValueString,
                        attribute.Property.QName, attribute.Value),
                };
            }
        }

        return null;
    }
}
