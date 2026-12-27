// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

namespace OfficeOpenXml;

/// <summary>
/// Represents an Open XML attribute.
/// </summary>
public readonly record struct OpenXmlAttribute
{
    internal OpenXmlAttribute(in OpenXmlQualifiedName qname, string prefix, string? value)
    {
        QName = qname;
        Value = value;
        Prefix = prefix;
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlAttribute structure using the supplied qualified name, namespace URI, and text value.
    /// </summary>
    /// <param name="qualifiedName">The qualified attribute name.</param>
    /// <param name="namespaceUri">The namespace URI of the attribute.</param>
    /// <param name="value">The text value of the attribute.</param>
    public OpenXmlAttribute(string qualifiedName, string namespaceUri, string? value)
    {
        if (string.IsNullOrEmpty(qualifiedName))
        {
            throw new ArgumentNullException(nameof(qualifiedName));
        }

        var parsed = PrefixName.Parse(qualifiedName);

        QName = new(namespaceUri, parsed.Name);
        Prefix = parsed.Prefix;
        Value = value;
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlAttribute structure using the supplied namespace prefix, local name, namespace URI, and text value.
    /// </summary>
    /// <param name="prefix">The namespace prefix of the attribute. </param>
    /// <param name="localName">The local name of the attribute.</param>
    /// <param name="namespaceUri">The namespace URI of the attribute.</param>
    /// <param name="value">The text value of the attribute.</param>
    public OpenXmlAttribute(string prefix, string localName, string namespaceUri, string? value)
    {
        if (string.IsNullOrEmpty(localName))
        {
            throw new ArgumentNullException(nameof(localName));
        }

        QName = new(namespaceUri, localName);
        Prefix = prefix;
        Value = value;
    }

    /// <summary>
    /// Gets the namespace URI of the current attribute.
    /// </summary>
    public string NamespaceUri => QName.Namespace.Uri;

    /// <summary>
    /// Gets the local name of the attribute.
    /// </summary>
    public string LocalName => QName.Name;

    /// <summary>
    /// Gets the namespace prefix of the current attribute.
    /// </summary>
    public string Prefix { get; }

    /// <summary>
    /// Gets the text value of the attribute.
    /// </summary>
    public string? Value { get; }

    /// <summary>
    /// Gets the qualified name of the attribute.
    /// </summary>
    public XmlQualifiedName XmlQualifiedName => new(LocalName, QName.Namespace.Uri);

    /// <summary>
    /// Gets the qualified name of the current attribute.
    /// </summary>
    public XName XName => XName.Get(LocalName, QName.Namespace.Uri);

    internal OpenXmlQualifiedName QName { get; }

    /// <summary>
    /// Gets the attribute as <c>prefix:name="value"</c>, for logs and debugging. The value isn't escaped.
    /// </summary>
    public override string ToString()
    {
        if (string.IsNullOrEmpty(Prefix))
        {
            return $"{LocalName}=\"{Value}\"";
        }

        return $"{Prefix}:{LocalName}=\"{Value}\"";
    }
}
