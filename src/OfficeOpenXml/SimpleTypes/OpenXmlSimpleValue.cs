// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents a generic value for simple value types (such as <see cref="int"/> , <see cref="uint"/>, <see cref="byte"/>, etc).
/// </summary>
/// <typeparam name="T">The type of the value.</typeparam>
[DebuggerDisplay("{InnerText}")]
public abstract class OpenXmlSimpleValue<T> : OpenXmlSimpleType
    where T : struct
{
    // Not a T?, because its padding would make every value 8 bytes larger. The base class has a flag for it.
    T innerValue;

    /// <summary>
    /// Initializes a new instance of the OpenXmlSimpleValue class.
    /// </summary>
    protected OpenXmlSimpleValue()
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlSimpleValue class.
    /// </summary>
    /// <param name="value">The value in type T.</param>
    protected OpenXmlSimpleValue(T value) => Value = value;

    /// <summary>
    /// Initializes a new instance of the OpenXmlSimpleValue class by deep copying the supplied OpenXmlSimpleValue class.
    /// </summary>
    /// <param name="source">The source OpenXmlSimleValue class.</param>
    protected OpenXmlSimpleValue(OpenXmlSimpleValue<T> source)
        : base(source) => InnerText = source.InnerText;

    private protected T? InnerValue
    {
        get
        {
            if (HasInnerValue)
            {
                return innerValue;
            }

            return null;
        }

        set
        {
            if (value.HasValue)
            {
                innerValue = value.GetValueOrDefault();
                HasInnerValue = true;
            }
            else
            {
                HasInnerValue = false;
            }
        }
    }

    /// <inheritdoc />
    public override bool HasValue
    {
        get
        {
            if (!InnerValue.HasValue && ShouldParse(TextValue) && TryParse(GetNumber(TextValue), out var parsed))
            {
                InnerValue = parsed;
            }

            return InnerValue.HasValue;
        }
    }

    /// <summary>
    /// Gets or sets the value of the simple value.
    /// </summary>
    public T Value
    {
        get
        {
            if (!InnerValue.HasValue && InnerText is not null && ShouldParse(InnerText))
            {
                InnerValue = Parse(GetNumber(InnerText));
            }

            return InnerValue!.Value;
        }

        set
        {
            ValidateSet(value);

            InnerValue = value;
            TextValue = null;
            MarkChanged();
        }
    }

    /// <inheritdoc />
    public override string? InnerText
    {
        get
        {
            if (TextValue is null && InnerValue.HasValue)
            {
                TextValue = GetText(InnerValue.Value);
            }

            return TextValue;
        }

        set
        {
            TextValue = value;
            InnerValue = null;
            MarkChanged();
        }
    }

    private protected virtual bool ShouldParse(string? value) => !string.IsNullOrEmpty(value);

    // What is parsed: the text, or the number of twips of a length with a unit. The text itself stays as it is, so
    // reading the value doesn't change what is saved.
    [return: NotNullIfNotNull(nameof(text))]
    string? GetNumber(string? text) =>
        AllowsUnit &&
        text is not null &&
        UnitLength.TryGetTwips(text, out var twips)
            ? twips
            : text;

    private protected virtual void ValidateSet(T value)
    {
    }

    private protected abstract string GetText(T input);

    /// <summary>
    /// Convert the text to meaningful value.
    /// </summary>
    private protected abstract T Parse(string input);

    internal sealed override bool IsValid => IsValidText(InnerText);

    /// <summary>
    /// Whether validation accepts the text. This can be stricter than <see cref="TryParse"/>, which also reads text
    /// that the schema type doesn't allow but that documents have.
    /// </summary>
    private protected virtual bool IsValidText(string? input) => TryParse(input, out _);

    /// <summary>
    /// Convert the text to meaningful value with no exceptions
    /// </summary>
    private protected virtual bool TryParse(string? input, out T value)
    {
        if (input is null || !ShouldParse(input))
        {
            value = default;
            return false;
        }

        try
        {
            value = Parse(input);
            return true;
        }
        catch (Exception)
        {
            value = default;
            return false;
        }
    }

    /// <summary>
    /// Implicitly converts the specified value to T.
    /// </summary>
    /// <param name="xmlAttribute">The OpenXmlSimpleValue instance.</param>
    /// <returns>The internal value in the OpenXmlSimpleValue class.</returns>
    public static implicit operator T(OpenXmlSimpleValue<T> xmlAttribute) => xmlAttribute.Value;

    /// <inheritdoc />
    public override bool Equals(object? obj)
    {
        if (obj is OpenXmlSimpleValue<T> openXmlSimpleValue)
        {
            return Value.Equals(openXmlSimpleValue.Value);
        }

        if (obj is T value)
        {
            return Value.Equals(value);
        }

        return false;
    }

    /// <inheritdoc />
    public override int GetHashCode() => Value.GetHashCode();
}
