// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Defines the OpenXmlPartWriter.
/// </summary>
public class OpenXmlPartWriter : OpenXmlWriter
{
    readonly XmlWriter xmlWriter;
    bool isLeafTextElementStart; // default is false

    // Of the element that was started last. Attributes and text are only written right after that
    string elementNamespace = "";

    // private Stack<OpenXmlElement> elementStack;

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to be written to.</param>
    public OpenXmlPartWriter(OpenXmlPart openXmlPart)
        : this(openXmlPart, Encoding.UTF8)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to be written to.</param>
    /// <param name="encoding">The encoding for the XML stream.</param>
    public OpenXmlPartWriter(OpenXmlPart openXmlPart, Encoding encoding)
    {
        var partStream = openXmlPart.GetStream(FileMode.Create);
        var settings = new XmlWriterSettings
        {
            CloseOutput = true,
            Encoding = encoding,
        };

        xmlWriter = XmlWriter.Create(partStream, settings);
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to be written to.</param>
    /// <param name="settings">The settings for the OpenXmlPartWriter.</param>
    public OpenXmlPartWriter(OpenXmlPart openXmlPart, OpenXmlPartWriterSettings settings)
    {
        var partStream = openXmlPart.GetStream(FileMode.Create);
        XmlWriterSettings xmlWriterSettings = new()
        {
            CloseOutput = true,
            Encoding = settings.Encoding,
#if NET
            Async = settings.Async,
#endif
        };

        xmlWriter = XmlWriter.Create(partStream, xmlWriterSettings);
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="partStream">The given part stream.</param>
    public OpenXmlPartWriter(Stream partStream)
        : this(partStream, Encoding.UTF8)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="partStream">The given part stream.</param>
    /// <param name="encoding">The encoding for the XML stream.</param>
    public OpenXmlPartWriter(Stream partStream, Encoding encoding)
    {
        var settings = new XmlWriterSettings
        {
            CloseOutput = false,
            Encoding = encoding,
        };

        xmlWriter = XmlWriter.Create(partStream, settings);
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartWriter.
    /// </summary>
    /// <param name="partStream">The given part stream.</param>
    /// <param name="settings">The settings for the OpenXmlPartWriter.</param>
    public OpenXmlPartWriter(Stream partStream, OpenXmlPartWriterSettings settings)
    {
        XmlWriterSettings xmlWriterSettings = new()
        {
            CloseOutput = settings.CloseOutput,
            Encoding = settings.Encoding,
#if NET
            Async = settings.Async,
#endif
        };

        xmlWriter = XmlWriter.Create(partStream, xmlWriterSettings);
    }

    #region public OpenXmlWriter methods

    /// <summary>
    /// Writes the XML declaration with the version "1.0".
    /// </summary>
    public override void WriteStartDocument()
    {
        ThrowIfObjectDisposed();

        xmlWriter.WriteStartDocument();
    }

    /// <summary>
    /// Writes the XML declaration with the version "1.0" and the standalone attribute.
    /// </summary>
    /// <param name="standalone">If true, it writes "standalone=yes"; if false, it writes "standalone=no". </param>
    public override void WriteStartDocument(bool standalone)
    {
        ThrowIfObjectDisposed();

        xmlWriter.WriteStartDocument(standalone);
    }

    /// <summary>
    /// Writes out a start element tag of the current element of the OpenXmlReader. And write all the attributes of the element.
    /// </summary>
    /// <param name="elementReader">The OpenXmlReader to read from. </param>
    public override void WriteStartElement(OpenXmlReader elementReader) => WriteStartElement(elementReader, elementReader.Attributes, elementReader.NamespaceDeclarations);

    /// <summary>
    /// Writes out a start element tag of the current element of the OpenXmlReader. And write the attributes in attributes.
    /// </summary>
    /// <param name="elementReader">The OpenXmlReader to read from. </param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    public override void WriteStartElement(OpenXmlReader elementReader, IEnumerable<OpenXmlAttribute>? attributes) => WriteStartElement(elementReader, attributes, elementReader.NamespaceDeclarations);

    /// <summary>
    /// Writes out a start element tag of the current element of the OpenXmlReader. And write the attributes in attributes.
    /// </summary>
    /// <param name="elementReader">The OpenXmlReader to read from. </param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    /// <param name="namespaceDeclarations">The namespace declarations to be written, can be null if no namespace declarations.</param>
    public override void WriteStartElement(OpenXmlReader elementReader, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        if (elementReader.IsEndElement)
        {
            throw new ArgumentOutOfRangeException(nameof(elementReader));
        }

        if (elementReader.IsMiscNode)
        {
            // OpenXmlMiscNode should be written by WriteElement( );
            throw new ArgumentOutOfRangeException(nameof(elementReader));
        }

        ThrowIfObjectDisposed();

        elementNamespace = elementReader.NamespaceUri;
        xmlWriter.WriteStartElement(elementReader.Prefix, elementReader.LocalName, elementNamespace);

        if (namespaceDeclarations is not null)
        {
            foreach (var item in namespaceDeclarations)
            {
                xmlWriter.WriteAttributeString(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value);
            }
        }

        if (attributes is not null)
        {
            // write attributes
            foreach (var attribute in attributes)
            {
                xmlWriter.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, elementNamespace));
            }
        }

        if (elementReader.ElementType.IsSubclassOf(typeof(OpenXmlLeafTextElement)))
        {
            isLeafTextElementStart = true;
        }
        else
        {
            isLeafTextElementStart = false;
        }
    }

    /// <summary>
    /// Writes out a start tag of the element and all the attributes of the element.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    public override void WriteStartElement(OpenXmlElement elementObject)
    {
        if (elementObject is OpenXmlMiscNode)
        {
            throw new ArgumentOutOfRangeException(nameof(elementObject));
        }

        ThrowIfObjectDisposed();

        elementNamespace = elementObject.NamespaceUri;
        xmlWriter.WriteStartElement(elementObject.Prefix, elementObject.LocalName, elementNamespace);

        // What GetAttributes returns, without the list. This is called for every row and cell of a worksheet.
        elementObject.WriteAttributeStrings(xmlWriter);

        if (elementObject is OpenXmlLeafTextElement)
        {
            isLeafTextElementStart = true;
        }
        else
        {
            isLeafTextElementStart = false;
        }
    }

    /// <summary>
    /// Writes out a start tag of the element. And write the attributes in attributes. The attributes of the element will be omitted.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    public override void WriteStartElement(OpenXmlElement elementObject, IEnumerable<OpenXmlAttribute>? attributes) => WriteStartElement(elementObject, attributes, elementObject.NamespaceDeclarations);

    /// <summary>
    /// Writes out a start tag of the element. And write the attributes in attributes. The attributes of the element will be omitted.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    /// <param name="namespaceDeclarations">The namespace declarations to be written, can be null if no namespace declarations.</param>
    public override void WriteStartElement(OpenXmlElement elementObject, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        if (elementObject is OpenXmlMiscNode)
        {
            throw new ArgumentOutOfRangeException(nameof(elementObject));
        }

        ThrowIfObjectDisposed();

        elementNamespace = elementObject.NamespaceUri;
        xmlWriter.WriteStartElement(elementObject.Prefix, elementObject.LocalName, elementNamespace);

        if (namespaceDeclarations is not null)
        {
            foreach (var item in namespaceDeclarations)
            {
                xmlWriter.WriteAttributeString(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value);
            }
        }

        if (attributes is not null)
        {
            // write attributes
            foreach (var attribute in attributes)
            {
                xmlWriter.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, elementNamespace));
            }
        }

        if (elementObject is OpenXmlLeafTextElement)
        {
            isLeafTextElementStart = true;
        }
        else
        {
            isLeafTextElementStart = false;
        }
    }

    /// <summary>
    /// Closes one element.
    /// </summary>
    public override void WriteEndElement()
    {
        ThrowIfObjectDisposed();

        xmlWriter.WriteEndElement();

        isLeafTextElementStart = false;
    }

    /// <summary>
    /// Writes the given text content.
    /// </summary>
    /// <param name="text">The text to be written. </param>
    public override void WriteString(string text)
    {
        ThrowIfObjectDisposed();

        if (isLeafTextElementStart)
        {
            xmlWriter.WriteString(XmlText.Get(text, elementNamespace));
        }
        else
        {
            throw new InvalidOperationException(ExceptionMessages.InvalidWriteStringCall);
        }

        // can continue WriteString(), so don't set isLeafTextElementStart to false.
    }

    /// <summary>
    /// Write the OpenXmlElement to the writer.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    public override void WriteElement(OpenXmlElement elementObject)
    {
        ThrowIfObjectDisposed();

        elementObject.WriteTo(xmlWriter);

        isLeafTextElementStart = false;
    }

    /// <summary>
    /// Close the writer.
    /// </summary>
    public override void Close()
    {
        xmlWriter.Close();

        isLeafTextElementStart = false;
    }

    #endregion

    // Async Methods
#if NET
    /// <summary>
    /// Asynchronously writes the XML declaration with the version "1.0".
    /// </summary>
    public override Task WriteStartDocumentAsync()
    {
        ThrowIfObjectDisposed();

        return xmlWriter.WriteStartDocumentAsync();
    }

    /// <summary>
    /// Asynchronously writes the XML declaration with the version "1.0" and the standalone attribute.
    /// </summary>
    /// <param name="standalone">If true, it writes "standalone=yes"; if false, it writes "standalone=no". </param>
    public override Task WriteStartDocumentAsync(bool standalone)
    {
        ThrowIfObjectDisposed();

        return xmlWriter.WriteStartDocumentAsync(standalone);
    }

    /// <summary>
    /// Asynchronously writes out a start tag of the element and all the attributes of the element.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    public async override Task WriteStartElementAsync(OpenXmlElement elementObject)
    {
        if (elementObject is OpenXmlMiscNode)
        {
            throw new ArgumentOutOfRangeException(nameof(elementObject));
        }

        ThrowIfObjectDisposed();

        elementNamespace = elementObject.NamespaceUri;
        await xmlWriter.WriteStartElementAsync(elementObject.Prefix, elementObject.LocalName, elementNamespace).ConfigureAwait(true);

        if (elementObject.HasAttributes)
        {
            // write attributes
            foreach (var attribute in elementObject.GetAttributes())
            {
                await xmlWriter.WriteAttributeStringAsync(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, elementNamespace)).ConfigureAwait(true);
            }
        }

        if (elementObject is OpenXmlLeafTextElement)
        {
            isLeafTextElementStart = true;
        }
        else
        {
            isLeafTextElementStart = false;
        }
    }

    /// <summary>
    /// Asynchronously writes out a start tag of the element. And write the attributes in attributes. The attributes of the element will be omitted.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    public override Task WriteStartElementAsync(OpenXmlElement elementObject, IEnumerable<OpenXmlAttribute>? attributes) => WriteStartElementAsync(elementObject, attributes, elementObject.NamespaceDeclarations);

    /// <summary>
    /// Asynchronously writes out a start tag of the element. And write the attributes in attributes. The attributes of the element will be omitted.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    /// <param name="attributes">The attributes to be written, can be null if no attributes.</param>
    /// <param name="namespaceDeclarations">The namespace declarations to be written, can be null if no namespace declarations.</param>
    public async override Task WriteStartElementAsync(OpenXmlElement elementObject, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        if (elementObject is OpenXmlMiscNode)
        {
            throw new ArgumentOutOfRangeException(nameof(elementObject));
        }

        ThrowIfObjectDisposed();

        elementNamespace = elementObject.NamespaceUri;
        await xmlWriter.WriteStartElementAsync(elementObject.Prefix, elementObject.LocalName, elementNamespace).ConfigureAwait(true);

        if (namespaceDeclarations is not null)
        {
            foreach (var item in namespaceDeclarations)
            {
                await xmlWriter.WriteAttributeStringAsync(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value).ConfigureAwait(true);
            }
        }

        if (attributes is not null)
        {
            // write attributes
            foreach (var attribute in attributes)
            {
                await xmlWriter.WriteAttributeStringAsync(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, elementNamespace)).ConfigureAwait(true);
            }
        }

        if (elementObject is OpenXmlLeafTextElement)
        {
            isLeafTextElementStart = true;
        }
        else
        {
            isLeafTextElementStart = false;
        }
    }

    /// <summary>
    /// Asynchronously closes one element.
    /// </summary>
    public override Task WriteEndElementAsync()
    {
        ThrowIfObjectDisposed();

        isLeafTextElementStart = false;

        return xmlWriter.WriteEndElementAsync();
    }

    /// <summary>
    /// Asynchronously writes the OpenXmlElement to the writer.
    /// </summary>
    /// <param name="elementObject">The OpenXmlElement object to be written.</param>
    public async override Task WriteElementAsync(OpenXmlElement elementObject)
    {
        ThrowIfObjectDisposed();

        await WriteAllAsync(elementObject).ConfigureAwait(true);

        isLeafTextElementStart = false;
    }

    // Writes the same as OpenXmlElement.WriteTo, which isn't async
    async Task WriteAllAsync(OpenXmlElement element)
    {
        // A comment, or an element that wasn't parsed yet
        if (element is OpenXmlMiscNode || !element.XmlParsed)
        {
            await xmlWriter.WriteRawAsync(element.RawOuterXml).ConfigureAwait(true);
            return;
        }

        var elementUri = element.NamespaceUri;
        await xmlWriter.WriteStartElementAsync(GetPrefix(element, elementUri), element.LocalName, elementUri).ConfigureAwait(true);

        if (element is OpenXmlPartRootElement root)
        {
            foreach (var item in root.GetNamespacesToAdd())
            {
                await xmlWriter.WriteAttributeStringAsync(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value).ConfigureAwait(true);
            }
        }

        foreach (var item in element.NamespaceDeclarations)
        {
            await xmlWriter.WriteAttributeStringAsync(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value).ConfigureAwait(true);
        }

        foreach (var attribute in element.GetAttributes())
        {
            var uri = attribute.NamespaceUri;
            var prefix = uri.Length == 0 ? null : xmlWriter.LookupPrefix(uri);
            if (prefix.IsNullOrEmpty())
            {
                prefix = attribute.Prefix;
            }

            await xmlWriter.WriteAttributeStringAsync(prefix, attribute.LocalName, uri, XmlText.Get(attribute.Value, elementUri)).ConfigureAwait(true);
        }

        // A leaf element that was read with children has them in the shadow element
        var content = element is OpenXmlLeafElement {ShadowElement: { } shadow} ? shadow : element;
        if (content.HasChildren)
        {
            foreach (var child in content.ChildElements)
            {
                await WriteAllAsync(child).ConfigureAwait(true);
            }
        }
        else if (content is OpenXmlLeafTextElement or OpenXmlUnknownElement)
        {
            await xmlWriter.WriteStringAsync(XmlText.Get(content.InnerText, content)).ConfigureAwait(true);
        }

        await xmlWriter.WriteEndElementAsync().ConfigureAwait(true);
    }

    string? GetPrefix(OpenXmlElement element, string uri)
    {
        if (element is OpenXmlUnknownElement)
        {
            return element.Prefix;
        }

        var prefix = element.LookupPrefixLocal(uri);
        if (prefix.IsNullOrEmpty())
        {
            prefix = xmlWriter.LookupPrefix(uri);
        }

        return prefix.IsNullOrEmpty() ? element.Prefix : prefix;
    }

    /// <summary>
    /// Asynchronously writes the given text content.
    /// </summary>
    /// <param name="text">The text to be written. </param>
    public override Task WriteStringAsync(string text)
    {
        ThrowIfObjectDisposed();

        if (isLeafTextElementStart)
        {
            return xmlWriter.WriteStringAsync(XmlText.Get(text, elementNamespace));
        }

        throw new InvalidOperationException(ExceptionMessages.InvalidWriteStringCall);

        // can continue WriteStringAsync(), so don't set isLeafTextElementStart to false.
    }
#endif
}
