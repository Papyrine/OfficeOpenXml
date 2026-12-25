// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml;

namespace OfficeOpenXml;

/// <summary>
/// Represents the <see cref="int"/> value for attributes.
/// </summary>
[DebuggerDisplay("{InnerText}")]
public class Int32Value : OpenXmlComparableSimpleValue<int>
{
    /// <summary>
    /// Initializes a new instance of the <see cref="Int32Value"/> class.
    /// </summary>
    public Int32Value()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="Int32Value"/> class using the supplied <see cref="int"/> value.
    /// </summary>
    /// <param name="value">The <see cref="int"/> value.</param>
    public Int32Value(int value)
        : base(value)
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="Int32Value"/> by deep copying the supplied <see cref="Int32Value"/> class.
    /// </summary>
    /// <param name="source">The source <see cref="Int32Value"/> class.</param>
    public Int32Value(Int32Value source)
        : base(source)
    {
    }

    private protected override string GetText(int input) => XmlConvert.ToString(input);

    // Percentage types, such as ST_PositiveFixedPercentage, are a number of 1000ths of a percent in transitional
    // documents. Strict documents have the other form that the standard allows, a percentage such as "50%".
    private protected override int Parse(string input)
    {
        if (!IsPercentage(input))
        {
            return XmlConvert.ToInt32(input);
        }

        var percent = decimal.Parse(Number(input), percentageStyles, NumberFormatInfo.InvariantInfo);

        // Throws an OverflowException when it doesn't fit, as XmlConvert does
        return decimal.ToInt32(ToThousandths(percent));
    }

    private protected override bool TryParse(string? input, out int value)
    {
        if (!IsPercentage(input))
        {
            return int.TryParse(input, XmlConvertNumberStyles.Integer, NumberFormatInfo.InvariantInfo, out value);
        }

        value = 0;

        // More than this can't fit, and multiplying a very large number throws
        if (!decimal.TryParse(Number(input), percentageStyles, NumberFormatInfo.InvariantInfo, out var percent) ||
            System.Math.Abs(percent) > maxPercent)
        {
            return false;
        }

        var thousandths = ToThousandths(percent);

        if (thousandths < int.MinValue || thousandths > int.MaxValue)
        {
            return false;
        }

        value = decimal.ToInt32(thousandths);
        return true;
    }

    // The schema type is still xsd:int, so validation reports a percentage
    private protected override bool IsValidText(string? input) =>
        int.TryParse(input, XmlConvertNumberStyles.Integer, NumberFormatInfo.InvariantInfo, out _);

    // No whitespace, exponents, NaN or infinity. Decimal also has no rounding errors.
    const NumberStyles percentageStyles = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint;

    const decimal maxPercent = int.MaxValue / 1000 + 1;

    static bool IsPercentage([NotNullWhen(true)] string? input) =>
        input is {Length: > 0} && input[input.Length - 1] == '%';

#if NET
    static ReadOnlySpan<char> Number(string percentage) => percentage.AsSpan(0, percentage.Length - 1);
#else
    static string Number(string percentage) => percentage.Substring(0, percentage.Length - 1);
#endif

    static decimal ToThousandths(decimal percent) =>
        System.Math.Round(percent * 1000, MidpointRounding.AwayFromZero);

    /// <summary>
    /// Implicitly converts the specified value to an <see cref="int"/> value.
    /// </summary>
    /// <param name="value">The <see cref="Int32Value"/> to convert.</param>
    /// <returns>
    /// The converted <see cref="int"/> value.
    /// </returns>
    /// <exception cref="InvalidOperationException">Thrown when <paramref name="value"/> is <c>null</c>.</exception>
    public static implicit operator int(Int32Value value)
    {
        if (value is null)
        {
            throw new InvalidOperationException(ExceptionMessages.ImplicitConversionExceptionOnNull);
        }

        return ToInt32(value);
    }

    /// <summary>
    /// Implicitly converts an <see cref="int"/> value to a specified <see cref="Int32Value"/> instance.
    /// </summary>
    /// <param name="value">The specified <see cref="int"/> value.</param>
    /// <returns>A new <see cref="Int32Value"/> instance with the value.</returns>
    public static implicit operator Int32Value(int value) => FromInt32(value);

    /// <summary>
    /// Returns a new <see cref="Int32Value"/> object that was created from an <see cref="int"/> value.
    /// </summary>
    /// <param name="value">An <see cref="int"/> value to use to create a new <see cref="Int32Value"/> object.</param>
    /// <returns>An <see cref="Int32Value"/> that corresponds to the value parameter.</returns>
    public static Int32Value FromInt32(int value) => new(value);

    /// <summary>
    /// Returns the <see cref="int"/> representation of an <see cref="Int32Value"/> object.
    /// </summary>
    /// <param name="value">
    /// An <see cref="Int32Value"/> object to use to retrieve an <see cref="int"/> representation.
    /// </param>
    /// <returns>An <see cref="int"/> value that represents an <see cref="Int32Value"/> object.</returns>
    public static int ToInt32(Int32Value value)
    {
        if (value is null)
        {
            throw new InvalidOperationException(ExceptionMessages.ImplicitConversionExceptionOnNull);
        }

        return value.Value;
    }

    private protected override OpenXmlSimpleType CloneImpl() => new Int32Value(this);
}
