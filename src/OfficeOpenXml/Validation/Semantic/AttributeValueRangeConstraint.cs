// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Validation;

/// <summary>
/// 1.3 Attribute value is a number, it must (or must not) in range of min to max.
/// If valid/invalid values are not numbers or not contiguous, AttributeValueSetConstraint should be used.
/// </summary>
class AttributeValueRangeConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly bool isValidRange; // "true" means attribute value must in range. And the meaning of "false" is opposite.
    readonly double minValue;
    readonly double maxValue;
    readonly bool minInclusive;
    readonly bool maxInclusive;

    public AttributeValueRangeConstraint(OpenXmlQualifiedName attribute, bool isValid, double minValue, bool minInclusive, double maxValue, bool maxInclusive)
        : base(SemanticValidationLevel.Element)
    {
        Debug.Assert(minValue <= maxValue);

        this.attribute = attribute;
        isValidRange = isValid;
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

        string minValueString;
        string maxValueString;

        if (attribute.Value is HexBinaryValue)
        {
            minValueString = SR.Format("{0:X}", (long)minValue);
            maxValueString = SR.Format("{0:X}", (long)maxValue);
        }
        else
        {
            minValueString = minValue.ToString(System.Globalization.CultureInfo.CurrentCulture);
            maxValueString = maxValue.ToString(System.Globalization.CultureInfo.CurrentCulture);
        }

        var subMsg = default(string);

        if (minInclusive)
        {
            if (!(minValue <= value))
            {
                subMsg = SR.Format(ValidationResources.Sch_MinInclusiveConstraintFailed, minValueString);
            }
        }
        else
        {
            if (!(minValue < value))
            {
                subMsg = SR.Format(ValidationResources.Sch_MinExclusiveConstraintFailed, minValueString);
            }
        }

        if (maxInclusive)
        {
            if (!(value <= maxValue))
            {
                subMsg = SR.Format(ValidationResources.Sch_MaxInclusiveConstraintFailed, maxValueString);
            }
        }
        else
        {
            if (!(value < maxValue))
            {
                subMsg = SR.Format(ValidationResources.Sch_MaxExclusiveConstraintFailed, maxValueString);
            }
        }

        if (subMsg is null)
        {
            return null;
        }
        else
        {
            return new()
            {
                Id = "Sem_AttributeValueDataTypeDetailed",
                ErrorType = ValidationErrorType.Schema,
                Node = element,
                Description = SR.Format(
                    ValidationResources.Sem_AttributeValueDataTypeDetailed,
                    attribute.Property.QName,
                    attribute.Value,
                    subMsg),
            };
        }
    }
}
