// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents the abstract base class for all simple types that are used in attributes.
/// </summary>
public abstract class OpenXmlSimpleType : ICloneable
{
    /// <summary>
    /// Initializes a new instance of the OpenXmlSimpleType class.
    /// </summary>
    protected OpenXmlSimpleType()
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlSimpleType class.
    /// </summary>
    /// <param name="source">The source OpenXmlSimpleType.</param>
    protected OpenXmlSimpleType(OpenXmlSimpleType source)
    {
        TextValue = source.TextValue;
        AllowsUnit = source.AllowsUnit;
    }

    /// <summary>
    /// Gets or sets the internal raw text value.
    /// DO NOT use this property. Only for OpenXmlSimpleType.cs internal use.
    /// </summary>
    private protected string? TextValue { get; set; }

    /// <summary>
    /// Gets a value indicating whether the underneath text value is a valid value.
    /// </summary>
    public virtual bool HasValue => TextValue is not null;

    internal abstract bool IsValid { get; }

    // The number of the save that this was last changed before, or SaveNumber.Loaded, with the flags in its lowest bits.
    // They are in one field, because with more of them a value of 4 bytes would make this 8 bytes larger.
    int state = SaveNumber.Current << flagBits;

    const int flagBits = 3;
    const int flags = (1 << flagBits) - 1;
    const int innerValueFlag = 1;
    const int itemsHandedOutFlag = 2;
    const int allowsUnitFlag = 4;

    /// <summary>
    /// Gets whether this was changed since the save with the given number. A value doesn't know its element, so this is
    /// how saving finds values that were changed. Everything that sets the value must call <see cref="MarkChanged"/>.
    /// </summary>
    internal bool IsChangedSince(int save) =>
        state >> flagBits >= save ||
        (ItemsHandedOut && !ItemsMatchText());

    /// <summary>
    /// Gets or sets a value indicating whether a list has handed out its items. They can then be changed without the
    /// list noticing, so from then on <see cref="IsChangedSince"/> has to look at them. No other value sets this, so
    /// that it costs them no more than reading a field.
    /// </summary>
    private protected bool ItemsHandedOut
    {
        get => GetFlag(itemsHandedOutFlag);
        set => SetFlag(itemsHandedOutFlag, value);
    }

    /// <summary>
    /// Gets or sets a value indicating whether an <see cref="OpenXmlSimpleValue{T}"/> has its value, and not only the
    /// text of it.
    /// </summary>
    private protected bool HasInnerValue
    {
        get => GetFlag(innerValueFlag);
        set => SetFlag(innerValueFlag, value);
    }

    /// <summary>
    /// Gets or sets a value indicating whether the text can be a length with a unit, such as 72pt, which is read as a
    /// number of twips. A value doesn't know its attribute, so the attributes that are lengths set this.
    /// </summary>
    internal bool AllowsUnit
    {
        get => GetFlag(allowsUnitFlag);
        set => SetFlag(allowsUnitFlag, value);
    }

    // Threads that only read can set the value from the text at the same time. Whoever sees the flag has to see what was
    // stored before it was set.
    bool GetFlag(int flag) => (Volatile.Read(ref state) & flag) != 0;

    void SetFlag(int flag, bool value) => Volatile.Write(ref state, value ? state | flag : state & ~flag);

    private protected virtual bool ItemsMatchText() => true;

    private protected void MarkChanged() => SetNumber(SaveNumber.Current);

    internal void MarkAsLoaded() => SetNumber(SaveNumber.Loaded);

    void SetNumber(int number) => state = (number << flagBits) | (state & flags);

    /// <summary>
    /// Gets or sets the inner XML text.
    /// </summary>
    public virtual string? InnerText
    {
        get => TextValue;

        set
        {
            TextValue = value;
            MarkChanged();
        }
    }

    internal virtual bool IsEnum => false;

    /// <summary>
    /// Returns a String that represents the current value.
    /// </summary>
    /// <returns>A String that represents the current value. </returns>
    public override string? ToString() => InnerText;

    /// <summary>
    /// Creates a duplicate of the current value.
    /// </summary>
    /// <remarks>
    /// This method is a deep copy clone.
    /// </remarks>
    /// <returns>The cloned value.</returns>
    public object Clone() => CloneImpl();

    private protected abstract OpenXmlSimpleType CloneImpl();

    /// <summary>
    /// Implicitly converts a specified attribute value to a String value.
    /// </summary>
    /// <param name="xmlAttribute">The OpenXmlSimpleType instance.</param>
    /// <returns>The converted string value.</returns>
    public static implicit operator string?(OpenXmlSimpleType? xmlAttribute) => xmlAttribute?.InnerText;

    /// <summary>
    /// Test whether the value is allowed in the specified file format version. Only for EnumValue.
    /// </summary>
    /// <param name="fileFormat">The file format version.</param>
    /// <returns>True if the value is defined in the specified file format version.</returns>
    /// <remarks>
    /// Method to support enum validation in schema validation.
    /// </remarks>
    internal virtual bool IsInVersion(FileFormatVersions fileFormat) => throw new NotImplementedException();
}
