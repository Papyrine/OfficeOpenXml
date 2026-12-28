// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// 1.3 Attribute value is a number, it must be in the range of min to max.
/// If valid/invalid values are not numbers or not contiguous, AttributeValueSetConstraint should be used.
/// </summary>
class AttributeValueRangeConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly double minValue;
    readonly double maxValue;
    readonly bool minInclusive;
    readonly bool maxInclusive;

    public AttributeValueRangeConstraint(OpenXmlQualifiedName attribute, double minValue, bool minInclusive, double maxValue, bool maxInclusive)
        : base(SemanticValidationLevel.Element)
    {
        Debug.Assert(minValue <= maxValue);

        this.attribute = attribute;
        this.minValue = minValue;
        this.maxValue = maxValue;
        this.minInclusive = minInclusive;
        this.maxInclusive = maxInclusive;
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

        if (attribute.Value is null || !attribute.Value.HasValue || string.IsNullOrEmpty(attribute.Value.InnerText))
        {
            return null;
        }

        // If value cannot be converted into double, that means attribute type is not correct.
        // That's job of schema validation, semantic validation will do nothing to avoid throw duplicated error.
        if (!GetAttrNumVal(attribute.Value, out var value))
        {
            return null;
        }

        var isAboveMin = minInclusive ? minValue <= value : minValue < value;
        var isBelowMax = maxInclusive ? value <= maxValue : value < maxValue;

        // Nearly every value is in the range, and only an error needs the limits as text
        if (isAboveMin && isBelowMax)
        {
            return null;
        }

        string message;
        double limit;

        // NaN is neither, and gets the message about the maximum
        if (isBelowMax)
        {
            message = minInclusive ? ValidationResources.Sch_MinInclusiveConstraintFailed : ValidationResources.Sch_MinExclusiveConstraintFailed;
            limit = minValue;
        }
        else
        {
            message = maxInclusive ? ValidationResources.Sch_MaxInclusiveConstraintFailed : ValidationResources.Sch_MaxExclusiveConstraintFailed;
            limit = maxValue;
        }

        var limitText = attribute.Value is HexBinaryValue
            ? SR.Format("{0:X}", (long)limit)
            : limit.ToString(CultureInfo.CurrentCulture);

        return new()
        {
            Id = "Sem_AttributeValueDataTypeDetailed",
            ErrorType = ValidationErrorType.Schema,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_AttributeValueDataTypeDetailed,
                attribute.Property.QName,
                attribute.Value,
                SR.Format(message, limitText)),
        };
    }
}
