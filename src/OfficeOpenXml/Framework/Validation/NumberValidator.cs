// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

sealed class NumberValidator : VersionedValidator, INameProvider
{
    public static IValidator Instance { get; } = new NumberValidator();

    static readonly XmlQualifiedName positiveQname = new("positiveInteger", "http://www.w3.org/2001/XMLSchema");
    static readonly XmlQualifiedName nonNegativeQname = new("nonNegativeInteger", "http://www.w3.org/2001/XMLSchema");

    long? minInclusive;
    long? maxInclusive;
    long? minExclusive;
    long? maxExclusive;

    public long MinInclusive
    {
        get => minInclusive.GetValueOrDefault();
        set => minInclusive = value;
    }

    public long MaxInclusive
    {
        get => maxInclusive.GetValueOrDefault();
        set => maxInclusive = value;
    }

    public long MinExclusive
    {
        get => minExclusive.GetValueOrDefault();
        set => minExclusive = value;
    }

    public long MaxExclusive
    {
        get => maxExclusive.GetValueOrDefault();
        set => maxExclusive = value;
    }

    public bool IsNonNegative { get; init; }

    public bool IsPositive { get; init; }

    public XmlQualifiedName? QName
    {
        get
        {
            if (IsPositive)
            {
                return positiveQname;
            }

            if (IsNonNegative)
            {
                return nonNegativeQname;
            }

            return null;
        }
    }

    protected override void ValidateVersion(ValidationContext context)
    {
        var current = context.Stack.Current;

        if (current?.Value is null || current.Property is null)
        {
            return;
        }

        var id = current.IsAttribute ? "Sch_AttributeValueDataTypeDetailed" : "Sch_ElementValueDataTypeDetailed";

        if (!current.Value.IsValid &&
            !IsLength(current.Value, context.FileFormat))
        {
            if (string.IsNullOrEmpty(current.Value.InnerText))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(GetDescription(current), current.Property.QName, current.Value.InnerText, current.IsAttribute ? ValidationResources.Sch_EmptyAttributeValue : ValidationResources.Sch_EmptyElementValue),
                    errorType: ValidationErrorType.Schema);
            }
            else
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(GetDescription(current), current.Property.QName, current.Value.InnerText, SR.Format(ValidationResources.Sch_StringIsNotValidValue, current.Value.InnerText, current.Property.TypeName)),
                    errorType: ValidationErrorType.Schema);
            }

            return;
        }

        if (TryGetValue(current.Value, out var value))
        {
            if (IsNonNegative && (value < 0 || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(GetDescription(current), current.Property.QName, current.Value, SR.Format(ValidationResources.Sch_StringIsNotValidValue, current.Value, nonNegativeQname)),
                    errorType: ValidationErrorType.Schema);
            }

            if (IsPositive && (value <= 0 || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(GetDescription(current), current.Property.QName, current.Value, SR.Format(ValidationResources.Sch_StringIsNotValidValue, current.Value, positiveQname)),
                    errorType: ValidationErrorType.Schema);
            }

            if (maxExclusive.HasValue && (value >= maxExclusive.Value || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(ValidationResources.Sch_MaxExclusiveConstraintFailed, MaxExclusive),
                    errorType: ValidationErrorType.Schema);
            }

            if (minExclusive.HasValue && (value <= minExclusive.Value || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(ValidationResources.Sch_MinExclusiveConstraintFailed, MinExclusive),
                    errorType: ValidationErrorType.Schema);
            }

            if (minInclusive.HasValue && (value < minInclusive.Value || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(ValidationResources.Sch_MinInclusiveConstraintFailed, MinInclusive),
                    errorType: ValidationErrorType.Schema);
            }

            if (maxInclusive.HasValue && (value > maxInclusive.Value || !IsValidNumber(value)))
            {
                context.CreateError(
                    id: id,
                    description: SR.Format(ValidationResources.Sch_MaxInclusiveConstraintFailed, MaxInclusive),
                    errorType: ValidationErrorType.Schema);
            }
        }
    }

    // The schema files have this pattern since Office 2010 for lengths that are strings, such as the indentation of a
    // paragraph. In the standard, those that are numbers here have the same types.
    static bool IsLength(OpenXmlSimpleType value, FileFormatVersions version) =>
        value is {AllowsUnit: true, HasValue: true, InnerText: { } text} &&
        version.AtLeast(FileFormatVersions.Office2010) &&
        isLength(text);

    static readonly Func<string, bool> isLength = SchemaPattern.Find(@"-?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)");

    // Getting it takes longer than the checks, so it is only done for an error
    static string GetDescription(ValidationElement current) => current.IsAttribute ? ValidationResources.Sch_AttributeValueDataTypeDetailed : ValidationResources.Sch_ElementValueDataTypeDetailed;

    static bool TryGetValue(OpenXmlSimpleType simpleType, out double value)
    {
        value = 0;

        if (!simpleType.HasValue)
        {
            return false;
        }

        if (simpleType is OpenXmlSimpleValue<byte> b)
        {
            value = b.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<sbyte> sb)
        {
            value = sb.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<long> l)
        {
            value = l.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<ulong> ul)
        {
            value = ul.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<int> i)
        {
            value = i.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<uint> ui)
        {
            value = ui.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<double> d)
        {
            value = d.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<float> f)
        {
            value = f.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<ushort> us)
        {
            value = us.Value;
        }
        else if (simpleType is OpenXmlSimpleValue<short> s)
        {
            value = s.Value;
        }
        else
        {
            return false;
        }

        return true;
    }

    static bool IsValidNumber(double value) => !double.IsNaN(value);
}
