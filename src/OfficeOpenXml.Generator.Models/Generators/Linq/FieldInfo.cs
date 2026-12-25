// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Models;

/// <summary>
/// Represents an XName field.
/// </summary>
class FieldInfo : IComparable<FieldInfo>,
    IEquatable<FieldInfo>
{
    const string emptyNamespace = "NoNamespace";

    readonly OpenXmlGeneratorServices services;

    readonly HashSet<SchemaType> elementMetadata = [];
    readonly HashSet<SchemaType> parentMetadata = [];
    readonly HashSet<SchemaType> childMetadata = [];

    readonly HashSet<SchemaType> attributeContainerMetadata = [];
    readonly HashSet<SchemaAttribute> attributeMetadata = [];

    readonly SortedSet<string> attributePropertyNames = new(StringComparer.Ordinal);

    /// <summary>
    /// Initializes a new instance with the given <see cref="QName" />.
    /// </summary>
    /// <param name="qName">The <see cref="QName" />.</param>
    public FieldInfo(QName qName, OpenXmlGeneratorServices services)
    {
        QName = qName;
        FieldName = qName.Name;
        this.services = services;
    }

    /// <summary>
    /// Gets the <see cref="QName" />.
    /// </summary>
    public QName QName { get; }

    /// <summary>
    /// Gets or sets the field name, e.g., "document".
    /// </summary>
    public string FieldName { get; set; }

    /// <summary>
    /// Gets the qualified field name, e.g., "W.document".
    /// </summary>
    public string QualifiedFieldName =>
        Prefix != string.Empty
            ? Prefix.ToUpperInvariant() + "." + FieldName
            : emptyNamespace + "." + FieldName;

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

    /// <summary>
    /// Gets the XML qualified name, e.g., "w:document".
    /// </summary>
    public string QualifiedName => string.IsNullOrEmpty(Prefix) ? LocalName : Prefix + ":" + LocalName;

    // These sort by prefix and then by name, which is the order of QName. Sorting the text "prefix:name" by
    // ordinal would put "s14:effect" before "s:text", because a digit comes before a colon.
    public IEnumerable<QName> ParentQualifiedNames =>
        parentMetadata
            .Select(_ => _.Name.QName)
            .Distinct()
            .Order();

    public IEnumerable<QName> ChildQualifiedNames =>
        childMetadata
            .Select(_ => _.Name.QName)
            .Distinct()
            .Order();

    public IEnumerable<QName> AttributeContainerQualifiedNames =>
        attributeContainerMetadata
            .Select(_ => _.Name.QName)
            .Distinct()
            .Order();

    public IEnumerable<QName> ElementAttributeQualifiedNames =>
        elementMetadata
            .SelectMany(_ => _.Attributes)
            .Select(_ => _.QName)
            .Distinct()
            .Order();

    public IEnumerable<string> ElementClassNames =>
        elementMetadata
            .Select(e => services.FindClassName(e.Name, fullyQualified: false))
            .Distinct()
            .Order(StringComparer.Ordinal);

    public IEnumerable<string> AttributePropertyNames => attributePropertyNames;

    public void AddElementMetadata(SchemaType element)
    {
        elementMetadata.Add(element);
    }

    public void AddParentElementMetadata(SchemaType? parent)
    {
        if (parent is not null)
        {
            parentMetadata.Add(parent);
        }
    }

    public void AddChildElementMetadata(SchemaType child)
    {
        childMetadata.Add(child);
    }

    public void AddAttributeMetadata(SchemaType element, SchemaAttribute attribute)
    {
        attributeContainerMetadata.Add(element);
        attributeMetadata.Add(attribute);

        var className = services.FindClassName(element.Name, fullyQualified: false);
        attributePropertyNames.Add(className + "." + attribute.PropertyName);
    }

    /// <inheritdoc />
    public int CompareTo(FieldInfo? other)
    {
        return other is null ? 1 : QName.CompareTo(other.QName);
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
    public override int GetHashCode()
    {
        return QName.GetHashCode();
    }

    public static bool operator ==(FieldInfo? left, FieldInfo? right)
    {
        return Equals(left, right);
    }

    public static bool operator !=(FieldInfo? left, FieldInfo? right)
    {
        return !Equals(left, right);
    }
}
