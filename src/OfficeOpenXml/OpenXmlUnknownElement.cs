// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents elements that are not defined in the Office Open XML ECMA standard.
/// </summary>
public class OpenXmlUnknownElement : OpenXmlCompositeElement
{
    string namespaceUri;
    string tagName;
    string prefix;
    string text;

    /// <summary>
    /// OpenXmlUnknownElement constructor
    /// </summary>
    internal protected OpenXmlUnknownElement()
    {
        tagName = string.Empty;
        prefix = string.Empty;
        namespaceUri = string.Empty;
        text = string.Empty;
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlUnknownElement class using
    /// the supplied element name.
    /// </summary>
    /// <param name="name">
    /// The element name.
    /// </param>
    public OpenXmlUnknownElement(string name)
        : this()
    {
        ArgumentNullException.ThrowIfNull(name);

        var parsed = PrefixName.Parse(name);

        prefix = parsed.Prefix;
        tagName = parsed.Name;
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlUnknownElement class using
    /// the supplied qualified element name and namespace URI.
    /// </summary>
    /// <param name="qualifiedName">The qualified element name.</param>
    /// <param name="namespaceUri">The namespace URI of the element.</param>
    public OpenXmlUnknownElement(string qualifiedName, string namespaceUri)
        : this()
    {
        ArgumentNullException.ThrowIfNull(qualifiedName);

        var parsed = PrefixName.Parse(qualifiedName);

        prefix = parsed.Prefix;
        tagName = parsed.Name;
        this.namespaceUri = namespaceUri;
    }

    internal OpenXmlUnknownElement(in OpenXmlQualifiedName qname, string prefix)
        : this(prefix, qname.Name, qname.Namespace.Uri)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlUnknownElement class using
    /// the supplied prefix, local name, and namespace URI.
    /// </summary>
    /// <param name="prefix">The namespace prefix of the element.</param>
    /// <param name="localName">The local name of the element.</param>
    /// <param name="namespaceUri">The namespace URI of the element.</param>
    public OpenXmlUnknownElement(string prefix, string localName, string namespaceUri)
        : this()
    {
        ArgumentNullException.ThrowIfNull(localName);

        prefix ??= string.Empty;

        namespaceUri ??= string.Empty;

        this.prefix = prefix;
        this.namespaceUri = namespaceUri;
        tagName = localName;
    }

    /// <inheritdoc/>
    public override string LocalName => tagName;

    /// <inheritdoc/>
    public override string NamespaceUri => namespaceUri;

    /// <inheritdoc/>
    public override string Prefix => prefix;

    /// <inheritdoc/>
    public override XmlQualifiedName XmlQualifiedName => new(tagName, namespaceUri);

    /// <inheritdoc/>
    public override string InnerText
    {
        get
        {
            if (HasChildren)
            {
                return base.InnerText;
            }
            else
            {
                return text;
            }
        }
    }

    /// <summary>
    /// Gets the text of the unknown element, only if the unknown element
    /// has only one child that is a text node.
    /// </summary>
    public string Text
    {
        get
        {
            MakeSureParsed();
            return text;
        }
    }

    /// <inheritdoc/>
    public override OpenXmlElement CloneNode(bool deep)
    {
        var element = new OpenXmlUnknownElement(prefix, tagName, namespaceUri)
        {
            text = Text,
        };

        element.CopyAttributes(this);

        if (deep)
        {
            element.CopyChildren(this, deep);
        }

        return element;
    }

    /// <inheritdoc/>
    internal override void WriteContentTo(XmlWriter w)
    {
        if (HasChildren)
        {
            base.WriteContentTo(w);
        }
        else if (Text is not null)
        {
            w.WriteString(Text);
        }
        else
        {
        }
    }

    /// <inheritdoc/>
    public override void WriteTo(XmlWriter xmlWriter)
    {
        ArgumentNullException.ThrowIfNull(xmlWriter);

        if (XmlParsed)
        {
            xmlWriter.WriteStartElement(Prefix, LocalName, NamespaceUri);
            WriteAttributesTo(xmlWriter);
            WriteContentTo(xmlWriter);
            xmlWriter.WriteEndElement();
        }
        else
        {
            xmlWriter.WriteRaw(RawOuterXml);
        }
    }

    /// <inheritdoc/>
    private protected override void LazyLoad(XmlReader xmlReader, OpenXmlElementContext? context)
    {
        tagName = xmlReader.LocalName;
        prefix = xmlReader.Prefix;
        namespaceUri = xmlReader.NamespaceURI;

        RawOuterXml = xmlReader.ReadOuterXml();
    }

    /// <inheritdoc/>
    private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context)
    {
        if (string.IsNullOrEmpty(tagName))
        {
            tagName = xmlReader.LocalName;
            prefix = xmlReader.Prefix;
            namespaceUri = xmlReader.NamespaceURI;
        }
        else
        {
            Debug.Assert(string.Equals(tagName, xmlReader.LocalName, StringComparison.Ordinal));
            Debug.Assert(string.Equals(prefix, xmlReader.Prefix, StringComparison.Ordinal));
            Debug.Assert(string.Equals(namespaceUri, xmlReader.NamespaceURI, StringComparison.Ordinal));
        }

        // load children elements
        base.Populate(xmlReader, loadMode, context);

        if (FirstChild is not null && FirstChild.NextSibling() is null)
        {
            // only one child
            if (FirstChild is OpenXmlMiscNode miscNode)
            {
                switch (miscNode.XmlNodeType)
                {
                    case XmlNodeType.Text:
                    case XmlNodeType.CDATA:
                    case XmlNodeType.SignificantWhitespace:
                        text = miscNode.LoadedValue;
                        RemoveChild(miscNode);
                        break;

                    case XmlNodeType.Whitespace: // O15:#3024890, OpenXmlUnknownElement ignores the Whitespace NodeType.
                    default:
                        break;
                }
            }
        }
    }
}
