// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Defines the Markup Compatibility Attributes.
/// </summary>
public class MarkupCompatibilityAttributes : IEquatable<MarkupCompatibilityAttributes>
{
    bool isAsLoaded;

    /// <summary>
    /// Gets a value indicating whether these are still as they were when their element was loaded.
    /// </summary>
    internal bool IsAsLoaded =>
        isAsLoaded &&
        Ignorable is null or { IsAsLoaded: true } &&
        ProcessContent is null or { IsAsLoaded: true } &&
        PreserveElements is null or { IsAsLoaded: true } &&
        PreserveAttributes is null or { IsAsLoaded: true } &&
        MustUnderstand is null or { IsAsLoaded: true };

    internal void MarkAsLoaded()
    {
        isAsLoaded = true;
        Ignorable?.MarkAsLoaded();
        ProcessContent?.MarkAsLoaded();
        PreserveElements?.MarkAsLoaded();
        PreserveAttributes?.MarkAsLoaded();
        MustUnderstand?.MarkAsLoaded();
    }

    /// <summary>
    /// Gets or sets a whitespace-delimited list of prefixes, where each
    ///  prefix identifies an ignorable namespace.
    /// </summary>
    public StringValue? Ignorable
    {
        get;
        set
        {
            field = value;
            isAsLoaded = false;
        }
    }

    /// <summary>
    /// Gets or sets a whitespace-delimited list of element-qualified names
    ///  that identify the expanded names of elements. The content of the
    ///  elements shall be processed, even if the elements themselves are
    ///  ignored.
    /// </summary>
    public StringValue? ProcessContent
    {
        get;
        set
        {
            field = value;
            isAsLoaded = false;
        }
    }

    /// <summary>
    /// Gets or sets a whitespace-delimited list of element qualified names
    ///  that identify the expanded names of elements. The elements are suggested
    ///  by a markup producer for preservation by markup editors, even if
    ///  the elements themselves are ignored.
    /// </summary>
    public StringValue? PreserveElements
    {
        get;
        set
        {
            field = value;
            isAsLoaded = false;
        }
    }

    /// <summary>
    /// Gets or sets a whitespace-delimited list of attribute qualified names
    ///  that identify expanded names of attributes. The attributes were
    ///  suggested by a markup producer for preservation by markup editors.
    /// </summary>
    public StringValue? PreserveAttributes
    {
        get;
        set
        {
            field = value;
            isAsLoaded = false;
        }
    }

    /// <summary>
    /// Gets or sets a whitespace-delimited list of prefixes that identify
    ///  a set of namespace names.
    /// </summary>
    public StringValue? MustUnderstand
    {
        get;
        set
        {
            field = value;
            isAsLoaded = false;
        }
    }

    /// <inheritdoc/>
    public override bool Equals(object? obj) => Equals(obj as MarkupCompatibilityAttributes);

    /// <inheritdoc/>
    public bool Equals(MarkupCompatibilityAttributes? other)
    {
        if (other == null)
        {
            return false;
        }

        if (ReferenceEquals(this, other))
        {
            return true;
        }

        return Equals(Ignorable, other.Ignorable)
            && Equals(ProcessContent, other.ProcessContent)
            && Equals(PreserveElements, other.PreserveElements)
            && Equals(PreserveAttributes, other.PreserveAttributes)
            && Equals(MustUnderstand, other.MustUnderstand);
    }

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        var hc = default(HashCode);

        hc.Add(Ignorable);
        hc.Add(ProcessContent);
        hc.Add(PreserveElements);
        hc.Add(PreserveAttributes);
        hc.Add(MustUnderstand);

        return hc.ToHashCode();
    }
}
