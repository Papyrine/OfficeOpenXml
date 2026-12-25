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
        ArgumentNullException.ThrowIfNull(source);

        TextValue = source.TextValue;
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

    /// <summary>
    /// Gets a value indicating whether this still has the value it had when its element was loaded. A value doesn't know
    /// its element, so this is how saving finds values that were changed. Everything that sets the value must clear it.
    /// </summary>
    internal bool IsAsLoaded
    {
        get => asLoaded && (!ItemsHandedOut || ItemsAreAsLoaded());
        private protected set => asLoaded = value;
    }

    bool asLoaded;

    /// <summary>
    /// Gets or sets a value indicating whether a list has handed out its items. They can then be changed without the
    /// list noticing, so from then on <see cref="IsAsLoaded"/> has to look at them. No other value sets this, so that
    /// it costs them no more than reading a field.
    /// </summary>
    private protected bool ItemsHandedOut { get; set; }

    private protected virtual bool ItemsAreAsLoaded() => true;

    internal void MarkAsLoaded() => IsAsLoaded = true;

    /// <summary>
    /// Gets or sets the inner XML text.
    /// </summary>
    public virtual string? InnerText
    {
        get => TextValue;

        set
        {
            TextValue = value;
            IsAsLoaded = false;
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
