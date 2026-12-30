// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents the Open XML part reader class.
/// </summary>
public class OpenXmlPartReader : OpenXmlReader
{
    readonly IRootElementFeature rootElements;
    readonly IOpenXmlNamespaceResolver resolver;
    readonly XmlReader xmlReader;
    readonly List<OpenXmlAttribute> attributeList = [];
    readonly List<KeyValuePair<string, string>> nsDecls = [];
    readonly Stack<OpenXmlElement> elementStack = new();

    // The elements aren't in a part, so each would look for the default metadata by itself
    readonly OpenXmlElementContext context;

    // Whether the attributes of the current element are in the lists. They are read when something asks for them.
    bool hasReadAttributes;

    // Whether the XML reader is still at the start of the current element, which has no children. It is loaded when
    // something needs its content, and skipped otherwise.
    bool isLeafUnread;

    [DebuggerBrowsable(DebuggerBrowsableState.Never)]
    readonly string? encoding;

    [DebuggerBrowsable(DebuggerBrowsableState.Never)]
    readonly bool? standalone;

    ElementState elementState;

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartReader class using the supplied OpenXmlPart class.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to read.</param>
    public OpenXmlPartReader(OpenXmlPart openXmlPart)
        : this(openXmlPart, options: default)
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="OpenXmlPartReader"/> class.
    /// </summary>
    /// <param name="openXmlPart">The <see cref="OpenXmlPart"/> to read.</param>
    /// <param name="options">Options on how to read the part.</param>
    public OpenXmlPartReader(OpenXmlPart openXmlPart, OpenXmlPartReaderOptions options)
        : this(GetPartStream(openXmlPart), openXmlPart.Features, options.UpdateForPart(openXmlPart))
    {
    }

    static Stream GetPartStream(OpenXmlPart openXmlPart) => openXmlPart.GetStream(FileMode.Open, FileAccess.Read);

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartReader class using the supplied OpenXmlPart and Boolean values.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to read.</param>
    /// <param name="readMiscNodes">Specify false to indicate to the reader to skip all miscellaneous nodes. The default value is false.</param>
    public OpenXmlPartReader(OpenXmlPart openXmlPart, bool readMiscNodes)
        : this(openXmlPart, new OpenXmlPartReaderOptions
        {
            ReadMiscellaneousNodes = readMiscNodes
        })
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartReader class using the supplied OpenXmlPart and Boolean values.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart to read.</param>
    /// <param name="readMiscNodes">Specify false to indicate to the reader to skip all miscellaneous nodes.</param>
    /// <param name="ignoreWhitespace">Specify true to indicate to the reader to ignore insignificant white space.</param>
    public OpenXmlPartReader(OpenXmlPart openXmlPart, bool readMiscNodes, bool ignoreWhitespace)
        : this(openXmlPart, new OpenXmlPartReaderOptions
        {
            ReadMiscellaneousNodes = readMiscNodes,
            IgnoreWhitespace = ignoreWhitespace
        })
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="OpenXmlPartReader"/> class.
    /// </summary>
    /// <param name="partStream">The stream for the part data.</param>
    /// <param name="features">A feature collection used to identify what parts and elements to create.</param>
    /// <param name="options">Options for how to read the <paramref name="partStream"/>.</param>
    public OpenXmlPartReader(Stream partStream, IFeatureCollection features, OpenXmlPartReaderOptions options)
        : base(options.ReadMiscellaneousNodes)
    {
        resolver = features.GetRequired<IOpenXmlNamespaceResolver>();
        rootElements = features.GetRequired<IRootElementFeature>();
        context = new(resolver, FeatureCollection.Default.GetRequired<ElementMetadataFactoryFeature>());
        xmlReader = CreateReader(partStream, options.CloseStream, options.MaxCharactersInPart, options.MaxDepthInPart, ignoreWhitespace: options.IgnoreWhitespace, out standalone, out encoding);
    }

    /// <summary>
    /// Gets the encoding of the XML file.
    /// </summary>
    /// <remarks>
    /// Returns null if encoding is not specified in the XML file.
    /// </remarks>
    public override string? Encoding
    {
        get
        {
            ThrowIfObjectDisposed();
            return encoding;
        }
    }

    /// <summary>
    /// Gets the standalone property of the XML file. Returns false if there is no "standalone" in the XML declaration stream.
    /// </summary>
    public override bool? StandaloneXml
    {
        get
        {
            ThrowIfObjectDisposed();

            // default is true for standalone
            // <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            return standalone;
        }
    }

    /// <summary>
    /// Gets the list of attributes of the current element.
    /// </summary>
    public override ReadOnlyCollection<OpenXmlAttribute> Attributes
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState is ElementState.Start or ElementState.LeafStart)
            {
                Debug.Assert(elementStack.Count > 0);

                LoadAttributes();
                return new(attributeList);
            }

            return NoAttributes;
        }
    }

    /// <summary>
    /// Gets the namespace declarations of the current element.
    /// </summary>
    public override IEnumerable<KeyValuePair<string, string>> NamespaceDeclarations
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState is ElementState.Start or ElementState.LeafStart)
            {
                Debug.Assert(elementStack.Count > 0);

                LoadAttributes();
                return nsDecls;
            }

            return [];
        }
    }

    /// <inheritdoc/>
    public override Type ElementType
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            return elementStack.Peek().GetType();
        }
    }

    /// <inheritdoc/>
    public override bool IsMiscNode
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (elementState == ElementState.MiscNode)
            {
                Debug.Assert(ElementType == typeof(OpenXmlMiscNode));
                return true;
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override bool IsStartElement
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (!IsMiscNode)
            {
                if (elementState is ElementState.Start or ElementState.LeafStart)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override bool IsEndElement
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            if (!IsMiscNode)
            {
                if (elementState is ElementState.End or ElementState.LeafEnd or ElementState.LoadEnd)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <inheritdoc/>
    public override int Depth
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            Debug.Assert(elementStack.Count > 0);
            return elementStack.Count - 1; // depth of root element is 0
        }
    }

    /// <inheritdoc/>
    public override bool EOF
    {
        get
        {
            ThrowIfObjectDisposed();
            return elementState == ElementState.EOF;
        }
    }

    /// <inheritdoc/>
    public override string LocalName
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().LocalName;
        }
    }

    /// <inheritdoc/>
    public override string NamespaceUri
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();
            return elementStack.Peek().NamespaceUri;
        }
    }

    /// <inheritdoc/>
    public override string Prefix
    {
        get
        {
            ThrowIfObjectDisposed();
            ThrowIfNull();
            ThrowIfEof();

            // An element without children can declare it itself
            LoadLeaf();
            return elementStack.Peek().Prefix;
        }
    }

    /// <inheritdoc/>
    public override bool Read()
    {
        ThrowIfObjectDisposed();
        var result = MoveToNextElement();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextElement();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override bool ReadFirstChild()
    {
        ThrowIfObjectDisposed();
        var result = MoveToFirstChild();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextSibling();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override bool ReadNextSibling()
    {
        ThrowIfObjectDisposed();
        var result = MoveToNextSibling();

        if (result && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (result && IsMiscNode)
            {
                result = MoveToNextSibling();
            }
        }

        return result;
    }

    /// <inheritdoc/>
    public override void Skip()
    {
        ThrowIfObjectDisposed();
        InnerSkip();

        if (!EOF && !ReadMiscNodes)
        {
            // skip miscellaneous node
            while (!EOF && IsMiscNode)
            {
                InnerSkip();
            }
        }
    }

    /// <inheritdoc/>
    public override IXmlLineInfo GetLineInfo() => XmlLineInfo.Get(xmlReader);

    #region private methods

    /// <summary>
    /// Moves to next element
    /// </summary>
    /// <returns>true if the next element was read successfully; false if there are no more elements to read. </returns>
    bool MoveToNextElement()
    {
        switch (elementState)
        {
            case ElementState.Null:
                return ReadRoot();

            case ElementState.EOF:
                return false;

            case ElementState.Start:
                break;

            case ElementState.End:
            case ElementState.MiscNode:
                // cursor is end element, pop stack
                elementStack.Pop();
                if (elementStack.Count == 0)
                {
                    elementState = ElementState.EOF;
                    return false;
                }

                break;

            case ElementState.LeafStart:
                // cursor is leaf element start
                // just change the state to element end
                // do not move the cursor
                elementState = ElementState.LeafEnd;
                return true;

            case ElementState.LeafEnd:
            case ElementState.LoadEnd:
                // cursor is end element, pop stack
                elementStack.Pop();
                if (elementStack.Count == 0)
                {
                    elementState = ElementState.EOF;
                    return false;
                }

                GetElementInformation();
                return true;

            default:
                break;
        }

        elementState = ElementState.Null;

        if (xmlReader.EOF || !xmlReader.Read())
        {
            elementState = ElementState.EOF;
            return false;
        }

        GetElementInformation();
        return true;
    }

    /// <summary>
    /// Move to first child
    /// </summary>
    /// <returns>true if the first child element was read successfully; false if there are no child elements to read. </returns>
    /// <remarks>Only can be called on element start. Current will move to the end tag if no child element.</remarks>
    bool MoveToFirstChild()
    {
        switch (elementState)
        {
            case ElementState.EOF:
                return false;

            case ElementState.Start:
                if (!xmlReader.Read())
                {
                    // should can read.
                    Debug.Assert(false);
                    return false;
                }

                GetElementInformation();
                if (elementState == ElementState.End)
                {
                    return false;
                }

                return true;

            case ElementState.LeafStart:
                elementState = ElementState.LeafEnd;
                return false;

            case ElementState.End:
            case ElementState.LeafEnd:
            case ElementState.LoadEnd:
            case ElementState.MiscNode:
                return false;

            case ElementState.Null:
                ThrowIfNull();
                break;

            default:
                break;
        }

        return false;
    }

    /// <summary>
    /// Move to  next sibling element
    /// </summary>
    /// <returns>true if the next sibling element was read successfully; false if there are no more sibling elements to read. </returns>
    /// <remarks>Current will move to the end tag of the parent if no more sibling element.</remarks>
    bool MoveToNextSibling()
    {
        if (elementState == ElementState.EOF)
        {
            return false;
        }

        InnerSkip();

        if (elementState == ElementState.EOF)
        {
            return false;
        }

        if (elementState == ElementState.End)
        {
            return false;
        }

        return true;
    }

    /// <summary>
    /// Skips the children of the current node.
    /// </summary>
    void InnerSkip()
    {
        switch (elementState)
        {
            case ElementState.Null:
                ThrowIfNull();
                break;

            case ElementState.EOF:
                return;

            case ElementState.Start:
            case ElementState.End:
            case ElementState.MiscNode:
                xmlReader.Skip();
                elementStack.Pop();
                GetElementInformation();
                return;

            case ElementState.LeafStart:
                // no move, just process cursor
                elementStack.Pop();
                GetElementInformation();
                return;

            case ElementState.LeafEnd:
            case ElementState.LoadEnd:
                // cursor is leaf element, pop stack, no move
                elementStack.Pop();
                GetElementInformation();
                return;

            default:
                break;
        }

        return;
    }

    #endregion

    /// <inheritdoc/>
    public override OpenXmlElement? LoadCurrentElement()
    {
        ThrowIfObjectDisposed();
        OpenXmlElement element;

        switch (elementState)
        {
            case ElementState.LeafStart:
                LoadLeaf(keepAttributes: false);
                element = elementStack.Peek();

                // stop at the end tag.
                elementState = ElementState.LoadEnd;
                return element;

            case ElementState.Start:
                element = elementStack.Peek();
                element.Load(xmlReader, OpenXmlLoadMode.Full, context);

                // stop at the end tag.
                elementState = ElementState.LoadEnd;
                return element;

            case ElementState.MiscNode:
                Debug.Assert(ReadMiscNodes);

                element = elementStack.Pop();
                element.Load(xmlReader, OpenXmlLoadMode.Full, context);

                // stop at next element.
                GetElementInformation();
                return element;

            case ElementState.Null:
                ThrowIfNull();
                break;

            case ElementState.EOF:
                ThrowIfEof();
                break;

            case ElementState.LoadEnd:
            case ElementState.End:
            case ElementState.LeafEnd:
                throw new InvalidOperationException(ExceptionMessages.ReaderInEndState);

            default:
                Debug.Assert(false);
                break;
        }

        return null;
    }

    /// <inheritdoc/>
    public override string GetText()
    {
        ThrowIfObjectDisposed();

        if (elementState == ElementState.LeafStart && elementStack.Peek() is OpenXmlLeafTextElement textElement)
        {
            LoadLeaf();
            return textElement.Text;
        }

        return string.Empty;
    }

    /// <inheritdoc/>
    public override void Close()
    {
        ThrowIfObjectDisposed();
        elementState = ElementState.EOF;
        elementStack.Clear();
        attributeList.Clear();
        nsDecls.Clear();
        xmlReader.Close();
    }

    XmlReader CreateReader(Stream partStream, bool closeInput, long maxCharactersInPart, int maxDepthInPart, bool ignoreWhitespace, out bool? standalone, out string? encoding)
    {
        var settings = new XmlReaderSettings
        {
            MaxCharactersInDocument = maxCharactersInPart,
            CloseInput = closeInput,
            IgnoreWhitespace = ignoreWhitespace,
            DtdProcessing = DtdProcessing.Prohibit,
        };

        var xmlReader = XmlConvertingReaderFactory.Create(partStream, resolver, settings, maxDepthInPart);

        xmlReader.Read();

        if (xmlReader.NodeType == XmlNodeType.XmlDeclaration)
        {
            encoding = xmlReader["encoding"];

            var standaloneRaw = xmlReader["standalone"];

            if (string.Equals("yes", standaloneRaw, StringComparison.Ordinal))
            {
                standalone = true;
            }
            else if (string.Equals("no", standaloneRaw, StringComparison.Ordinal))
            {
                standalone = false;
            }
            else
            {
                standalone = null;
            }
        }
        else
        {
            encoding = null;
            standalone = null;
        }

        return xmlReader;
    }

    bool ReadRoot()
    {
        Debug.Assert(elementState == ElementState.Null);
        Debug.Assert(elementStack.Count == 0);

        // TODO: should we take care of entity? <!DOCTYPE page [ <!ENTITY company "Microsoft"> ]>
        // TODO: is it OK that we skip all prologue ( DOCTYPE, Comment, PT ) ?
        xmlReader.MoveToContent();

        while (!xmlReader.EOF && xmlReader.NodeType != XmlNodeType.Element)
        {
            xmlReader.Skip();
        }

        if (xmlReader.EOF || !xmlReader.IsStartElement())
        {
            throw new InvalidDataException(ExceptionMessages.PartIsEmpty);
        }

        // create the root element object
        var rootElement = CreateElement(new(xmlReader.NamespaceURI, xmlReader.LocalName));

        if (rootElement is null)
        {
            throw new InvalidDataException(ExceptionMessages.PartUnknown);
        }

        elementStack.Push(rootElement);
        StartElement(isLeaf: xmlReader.IsEmptyElement);
        return true;
    }

    void StartElement(bool isLeaf)
    {
        attributeList.Clear();
        nsDecls.Clear();
        hasReadAttributes = false;
        isLeafUnread = isLeaf;
        elementState = isLeaf ? ElementState.LeafStart : ElementState.Start;
    }

    void LoadLeaf(bool keepAttributes = true)
    {
        if (!isLeafUnread)
        {
            return;
        }

        // Loading moves the XML reader past them
        if (keepAttributes)
        {
            LoadAttributes();
        }

        elementStack.Peek().Load(xmlReader, OpenXmlLoadMode.Full, context);
        isLeafUnread = false;
    }

    OpenXmlElement CreateElement(in OpenXmlQualifiedName qname)
    {
        if (rootElements.TryCreate(qname, out var element))
        {
            element.SeedMetadata(context.MetadataFactory);
            return element;
        }

        // return unknown element instead of throw exception.
        return new OpenXmlUnknownElement(xmlReader.Prefix, xmlReader.LocalName, xmlReader.NamespaceURI);
    }

    void LoadAttributes()
    {
        if (hasReadAttributes)
        {
            return;
        }

        hasReadAttributes = true;

        // read attributes
        if (xmlReader.HasAttributes)
        {
            while (xmlReader.MoveToNextAttribute())
            {
                if (xmlReader.Prefix == OpenXmlElementContext.XmlnsPrefix)
                {
                    nsDecls.Add(new(xmlReader.LocalName, xmlReader.Value));
                }
                else
                {
                    attributeList.Add(new(xmlReader.Prefix, xmlReader.LocalName, xmlReader.NamespaceURI, xmlReader.Value));
                }
            }

            // Moves the reader back to the element node.
            xmlReader.MoveToElement();
        }
    }

    void GetElementInformation()
    {
        if (isLeafUnread)
        {
            isLeafUnread = false;
            xmlReader.Skip();
        }

        if (xmlReader.EOF)
        {
            Debug.Assert(elementStack.Count == 0);

            elementState = ElementState.EOF;
            return;
        }

        Debug.Assert(elementStack.Count > 0);

        OpenXmlElement element;
        switch (xmlReader.NodeType)
        {
            case XmlNodeType.EndElement:
                elementState = ElementState.End;
                break;

            case XmlNodeType.Element:
                element = CreateChildElement();
                element.SeedMetadata(context.MetadataFactory);
                elementStack.Push(element);
                StartElement(isLeaf: xmlReader.IsEmptyElement || element is OpenXmlLeafElement);
                break;

            default:
                // non element ( PI, Comment, Notation, XmlDeclaration )
                element = CreateChildElement();
                ((OpenXmlMiscNode) element).LoadOuterXml(xmlReader);
                elementStack.Push(element);
                elementState = ElementState.MiscNode;
                break;
        }
    }

    OpenXmlElement CreateChildElement()
    {
        Debug.Assert(elementStack.Count > 0);

        var element = elementStack.Peek();

        // AlternateContent / Choice / Fallback needs special treatment
        // The ElementFactory( ) of the Choice / Fallback depends on the parent of AlternateContentChoice
        // TODO: find a better solution
        if (element is AlternateContentChoice or AlternateContentFallback)
        {
            if (elementStack.Count > 2)
            {
                var topElement = elementStack.Pop();
                var acElement = elementStack.Pop();

                var parentsParent = elementStack.Peek().CloneNode(false);

                elementStack.Push(acElement);
                elementStack.Push(topElement);

                element = topElement.CloneNode(false);
                acElement = new AlternateContent();
                acElement.AppendChild(element);
                parentsParent.AppendChild(acElement);
            }
        }

        return element.ElementFactory(xmlReader);
    }

    void ThrowIfNull()
    {
        if (elementState == ElementState.Null)
        {
            throw new InvalidOperationException(ExceptionMessages.ReaderInNullState);
        }
    }

    void ThrowIfEof()
    {
        if (elementState == ElementState.EOF || elementStack.Count <= 0)
        {
            throw new InvalidOperationException(ExceptionMessages.ReaderInEofState);
        }
    }
}
