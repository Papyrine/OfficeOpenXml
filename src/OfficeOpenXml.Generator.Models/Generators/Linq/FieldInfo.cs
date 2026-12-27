// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Models;

/// <summary>
/// Represents an XName field.
/// </summary>
class FieldInfo(QName qName, OpenXmlGeneratorServices services) :
    IComparable<FieldInfo>,
    IEquatable<FieldInfo>
{
    /// <summary>
    /// Gets the <see cref="QName" />.
    /// </summary>
    public QName QName { get; } = qName;

    /// <summary>
    /// Gets or sets the field name, e.g., "document".
    /// </summary>
    public string FieldName { get; set; } = qName.Name;

    /// <summary>
    /// Gets the XML prefix, e.g., "w".
    /// </summary>
    public string Prefix => QName.Prefix;

    /// <summary>
    /// Gets the XML namespace name, e.g., "http://schemas.openxmlformats.org/wordprocessingml/2006/main".
    /// </summary>
    public string NamespaceName => services.GetNamespaceInfo(QName.Prefix).Uri;

    /// <summary>
    ///  Gets the XML local name, e.g., "document".
    /// </summary>
    public string LocalName => QName.Name;

    /// <inheritdoc />
    public int CompareTo(FieldInfo? other)
    {
        if (other is null)
        {
            return 1;
        }

        return QName.CompareTo(other.QName);
    }

    /// <inheritdoc />
    public bool Equals(FieldInfo? other)
        => other is not null && QName.Equals(other.QName);

    /// <inheritdoc />
    public override bool Equals(object? obj)
    {
        if (obj is null)
        {
            return false;
        }

        if (ReferenceEquals(this, obj))
        {
            return true;
        }

        return obj.GetType() == GetType() && Equals((FieldInfo) obj);
    }

    /// <inheritdoc />
    public override int GetHashCode() =>
        QName.GetHashCode();

    public static bool operator ==(FieldInfo? left, FieldInfo? right) =>
        Equals(left, right);

    public static bool operator !=(FieldInfo? left, FieldInfo? right) =>
        !Equals(left, right);
}
