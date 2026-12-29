// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

namespace OfficeOpenXml;

/// <summary>
/// Represents a base class that all elements in an Office Open XML document derive from.
/// </summary>
/// <remarks>
/// Annotations will not be cloned when calling <see cref="Clone"/> and <see cref="CloneNode(bool)"/>.
/// </remarks>
public abstract class OpenXmlElement : IEnumerable<OpenXmlElement>,
    ICloneable
{
    // What most elements don't have is kept in one object, so that it only costs each element one reference
    RareElementState? rareState;

    RareElementState RareState => rareState ?? CreateRareState();

    // Reading a child by index stores something here, so several threads that only read can create it at the same time.
    // The first one is kept.
    RareElementState CreateRareState()
    {
        Interlocked.CompareExchange(ref rareState, new(), null);

        return rareState;
    }

    // Only created for a composite element that had to search its children
    private protected ChildLookup? ChildLookup => rareState?.ChildLookup;

    // Several threads that only read can get here at the same time. Each lookup works by itself, so it doesn't matter
    // which one is kept.
    private protected ChildLookup GetOrAddChildLookup() => RareState.ChildLookup ??= new();

    // attributes not defined in schema
    List<OpenXmlAttribute>? ExtendedAttributesField
    {
        get => rareState?.ExtendedAttributesField;

        set
        {
            if (value is not null || rareState is not null)
            {
                RareState.ExtendedAttributesField = value;
            }
        }
    }

    /// <summary>
    /// Gets a <see cref="IFeatureCollection"/> for the current element. This feature collection will be read-only, but will inherit features from its parent part and package if available.
    /// </summary>
    public IFeatureCollection Features => RareState.Features ??= CreateFeatures();

    private protected virtual IFeatureCollection CreateFeatures() => new ElementFeatureCollection(this);

    // Doesn't use Features, because that creates a feature collection for the element
    IOpenXmlNamespaceResolver NamespaceResolver => ElementFeatureCollection.GetInherited<IOpenXmlNamespaceResolver>(this);

    MarkupCompatibilityAttributes? McAttributesFiled
    {
        get => rareState?.McAttributes;

        set
        {
            if (value is not null || rareState is not null)
            {
                RareState.McAttributes = value;
            }
        }
    }

    internal List<KeyValuePair<string, string>>? NamespaceDeclField
    {
        get => rareState?.NsMappings;

        set
        {
            if (value is not null || rareState is not null)
            {
                RareState.NsMappings = value;
            }
        }
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlElement class.
    /// </summary>
    protected OpenXmlElement()
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlElement class using the supplied outer XML of the element.
    /// </summary>
    /// <param name="outerXml">The outer XML of the element.</param>
    protected OpenXmlElement(string outerXml)
        : this()
    {
        if (!string.IsNullOrEmpty(outerXml))
        {
            if (!ValidOuterXml(outerXml, NamespaceUri, LocalName))
            {
                throw new ArgumentException(ExceptionMessages.InvalidOuterXml, nameof(outerXml));
            }

            RawOuterXml = outerXml;
        }
    }

    #region internal properties

    /// <summary>
    /// Gets or sets the next element in the linked list.
    /// </summary>
    internal OpenXmlElement? Next { get; set; }

    /// <summary>
    /// Gets a value indicating whether the inner raw xml is parsed.
    /// </summary>
    internal bool XmlParsed => string.IsNullOrEmpty(rareState?.RawOuterXml);

    /// <summary>
    /// Gets or sets the raw OuterXml.
    /// </summary>
    internal string RawOuterXml
    {
        get => rareState?.RawOuterXml ?? string.Empty;

        set
        {
            if (!string.IsNullOrEmpty(value) || rareState is not null)
            {
                RareState.RawOuterXml = value;
            }
        }
    }

    // The metadata and the attribute values are two fields and not one ElementMetadataState, because a struct with both
    // can't be assigned in one step: another thread could read it half written. They are also created at different
    // times: an element needs its metadata to create its children, whether or not it has attributes.
    IElementMetadata? metadata;
    object?[]? attributeData;

    /// <summary>
    /// Gets an array of fixed attributes (attributes that are defined in the schema) without forcing any parsing of the element.
    /// If parsing is required, please use <see cref="ParsedState"/>
    /// </summary>
    private protected ElementMetadataState RawState
    {
        get
        {
            var elementMetadata = Metadata;

            return new(elementMetadata, attributeData ??= AttributeCollection.CreateData(elementMetadata.Attributes));
        }
    }

    /// <summary>
    /// Gets the attribute values that are already stored, without making room for them. Until an attribute is set or
    /// loaded there is none, and making it would be most of what reading or writing an element allocates.
    /// </summary>
    AttributeCollection StoredAttributes
        => attributeData is null ? default : new(Metadata.Attributes, attributeData);

    internal IElementMetadata Metadata => metadata ??= CreateMetadata();

    // Doesn't use Features, because that creates a feature collection for the element. The feature collection gets the
    // metadata from here, so the two can't differ.
    IElementMetadata CreateMetadata()
        => ElementFeatureCollection.GetInherited<IElementMetadataFactoryFeature>(this).GetMetadata(this);

    /// <summary>
    /// Gets an array of fixed attributes which will be parsed out if they are not yet parsed. If parsing is not required, please
    /// use <see cref="RawState"/>.
    /// </summary>
    internal ElementMetadataState ParsedState
    {
        get
        {
            MakeSureParsed();
            return RawState;
        }
    }

    internal virtual void ConfigureMetadata(ElementMetadata.Builder builder)
    {
    }

    private protected virtual void SetAttribute<TSimpleType>(TSimpleType? value, [CallerMemberName] string propertyName = null!)
        where TSimpleType : OpenXmlSimpleType
    {
        ParsedState.Attributes.GetProperty(propertyName).Value = value;
        MarkChanged();
    }

    private protected TSimpleType? GetAttribute<TSimpleType>([CallerMemberName] string propertyName = null!)
        where TSimpleType : OpenXmlSimpleType
        => ParsedState.Attributes.GetProperty(propertyName).Value as TSimpleType;

    #endregion

    #region public properties

    /// <summary>
    /// Makes sure that saving writes the part this element is in. Everything that changes an element has to call this,
    /// except for changes to an attribute value itself, which <see cref="HasEditedValues"/> finds.
    /// </summary>
    private protected void MarkChanged() => GetPartRoot()?.IsAsLoaded = false;

    /// <summary>
    /// Gets the root element that this is below, or null when the elements aren't for a part.
    /// </summary>
    private protected OpenXmlPartRootElement? GetPartRoot()
    {
        var element = this;
        while (element.Parent is { } parent)
        {
            element = parent;
        }

        return element as OpenXmlPartRootElement;
    }

    /// <summary>
    /// Gets whether the value of an attribute was changed since the save with the given number, in this element or one
    /// below it. Attributes that were added or removed call <see cref="MarkChanged"/>.
    /// </summary>
    internal virtual bool HasEditedValues(int save)
    {
        // An attribute that still only has its text is as it was loaded, and has no value yet. This must not create it.
        if (attributeData is not null)
        {
            foreach (var attribute in attributeData)
            {
                if (attribute is OpenXmlSimpleType value && value.IsChangedSince(save))
                {
                    return true;
                }
            }
        }

        return McAttributesFiled?.IsChangedSince(save) == true;
    }

    /// <summary>
    /// Gets the OpenXmlElementContext of the current element.
    /// </summary>
    public OpenXmlElementContext? OpenXmlElementContext => RootElementContext;

    /// <summary>
    /// Gets the OpenXmlElementContext from the root element.
    /// </summary>
    internal virtual OpenXmlElementContext? RootElementContext => Parent?.RootElementContext;

    /// <summary>
    /// Gets the first child of the OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic) if there is no such OpenXmlElement element.
    /// </summary>
    [SuppressMessage("Naming", "CA1721:Property names should not match get methods", Justification = "Existing API")]
    public virtual OpenXmlElement? FirstChild => null;

    /// <summary>
    /// Gets the last child of the OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic) if there is no such OpenXmlElement element.
    /// </summary>
    public virtual OpenXmlElement? LastChild => null;

    /// <summary>
    /// Gets a value indicating whether the current element has any attributes.
    /// </summary>
    public bool HasAttributes
    {
        get
        {
            MakeSureParsed();
            if (ExtendedAttributesField is { Count: > 0 })
            {
                return true;
            }

            foreach (var attribute in StoredAttributes)
            {
                if (attribute.HasValue)
                {
                    return true;
                }
            }

            if (MCAttributeCount() > 0)
            {
                return true;
            }

            return false;
        }
    }

    /// <summary>
    /// Gets all extended attributes (attributes not defined in the schema) of the current element.
    /// </summary>
    public IEnumerable<OpenXmlAttribute> ExtendedAttributes
    {
        get
        {
            MakeSureParsed();
            if (ExtendedAttributesField is not null)
            {
                return ExtendedAttributesField;
            }

            return [];
        }
    }

    /// <summary>
    /// Gets a value indicating whether the current element has any child elements.
    /// </summary>
    public abstract bool HasChildren { get; }

    /// <summary>
    /// Gets all the child nodes of the current element.
    /// </summary>
    public OpenXmlElementList ChildElements => new(this);

    /// <summary>
    /// Gets the parent element of the current element.
    /// </summary>
    public OpenXmlElement? Parent { get; internal set; }

    /// <summary>
    /// Gets the namespace URI of the current element.
    /// </summary>
    public virtual string NamespaceUri => Metadata.Type.Name.Namespace.Uri;

    /// <summary>
    /// Gets the local name of the current element.
    /// </summary>
    public virtual string LocalName => Metadata.Type.Name.Name;

    internal OpenXmlQualifiedName QName => new(NamespaceUri, LocalName);

    /// <summary>
    /// Gets the namespace prefix of current element.
    /// </summary>
    public virtual string Prefix
    {
        get
        {
            MakeSureParsed();

            var prefix = LookupPrefix(NamespaceUri);

            if (!prefix.IsNullOrEmpty())
            {
                return prefix;
            }

            return NamespaceResolver.LookupPrefix(QName.Namespace.Uri) ?? string.Empty;
        }
    }

    /// <summary>
    /// Gets all the namespace declarations defined in the current element. Returns an empty enumerator if there is no namespace declaration.
    /// </summary>
    public IEnumerable<KeyValuePair<string, string>> NamespaceDeclarations
    {
        get
        {
            MakeSureParsed();
            if (NamespaceDeclField is null)
            {
                return [];
            }

            return NamespaceDeclField;
        }
    }

    /// <summary>
    /// Gets the qualified name of the current element.
    /// </summary>
    public virtual XmlQualifiedName XmlQualifiedName => new(LocalName, NamespaceUri);

    /// <summary>
    /// Gets the qualified name of the current element.
    /// </summary>
    public virtual XName XName => XName.Get(LocalName, NamespaceUri);

    /// <summary>
    /// Gets or sets the concatenated values of the node and all of its children.
    /// </summary>
    public virtual string InnerText
    {
        get => string.Empty;
        protected set => throw new InvalidOperationException();
    }

    /// <summary>
    /// Adds <see cref="InnerText"/> to that of a parent. An element with children adds the text of each, so that the
    /// text isn't copied once for every level between it and the element that was asked for its text.
    /// </summary>
    internal virtual void CollectInnerText(ref TextCollector text) => text.Add(InnerText);

    /// <summary>
    /// Gets or sets the markup that represents only the child elements of the current element.
    /// </summary>
    public virtual string InnerXml
    {
        get
        {
            if (XmlParsed)
            {
                using var w = new StringWriter(CultureInfo.InvariantCulture);
                using (var writer2 = new XmlDOMTextWriter(w))
                {
                    WriteContentTo(writer2);
                }

                return w.ToString();
            }

            using TextReader stringReader = new StringReader(RawOuterXml);
            using var xmlReader = XmlConvertingReaderFactory.Create(stringReader, NamespaceResolver);
            xmlReader.Read();
            return xmlReader.ReadInnerXml();
        }

        set => throw new InvalidOperationException(ExceptionMessages.InnerXmlCannotBeSet);
    }

    /// <summary>
    /// Gets the markup that represents the current element and all of its child elements.
    /// </summary>
    public string OuterXml
    {
        get
        {
            if (XmlParsed)
            {
                // namespace, this element and attributes
                using var w = new StringWriter(CultureInfo.InvariantCulture);
                using (var writer2 = new XmlDOMTextWriter(w))
                {
                    WriteTo(writer2);
                }

                return w.ToString();
            }

            return RawOuterXml;
        }

        internal set
        {
            if (XmlParsed)
            {
                RemoveAllChildren();
                NamespaceDeclField = null;
                ExtendedAttributesField = null;

                foreach (var attribute in StoredAttributes)
                {
                    attribute.Value = null;
                }

                MCAttributes = null;
            }

            RawOuterXml = value;
        }
    }

    #endregion

    #region public methods

    /// <summary>
    /// Gets an Open XML attribute with the specified tag name and namespace URI.
    /// </summary>
    /// <param name="localName">The tag name.</param>
    /// <param name="namespaceUri">The namespace URI.</param>
    /// <returns>Returns a clone of the OpenXmlAttribute with local name equal to "localName" and namespace URI equal to "namespaceUri".</returns>
    /// <exception cref="ArgumentOutOfRangeException">When the "localName" is empty.</exception>
    /// <exception cref="KeyNotFoundException">When the element does not have the specified attribute.</exception>
    public OpenXmlAttribute GetAttribute(string localName, string? namespaceUri)
    {
        // treat null string as empty.
        namespaceUri ??= string.Empty;

        if (localName.Length == 0)
        {
            throw new ArgumentOutOfRangeException(nameof(localName), ExceptionMessages.StringIsEmpty);
        }

        return GetAttribute(new(namespaceUri, localName));
    }

    OpenXmlAttribute GetAttribute(in OpenXmlQualifiedName qname)
    {
        if (HasAttributes)
        {
            foreach (var attribute in ParsedState.Attributes)
            {
                if (attribute.HasValue && attribute.Property.QName.Equals(qname))
                {
                    var prefix = NamespaceResolver.LookupPrefix(qname.Namespace.Uri) ?? string.Empty;
                    return new(qname, prefix, attribute.InnerText);
                }
            }

            foreach (var extendedAttribute in ExtendedAttributes)
            {
                if (extendedAttribute.QName.Equals(qname))
                {
                    // clone a copy
                    return new(extendedAttribute.Prefix, extendedAttribute.LocalName, extendedAttribute.NamespaceUri, extendedAttribute.Value);
                }
            }

            if (qname.Namespace.Uri == AlternateContent.MarkupCompatibilityNamespace)
            {
                return GetMCAttribute(qname.Name);
            }
        }

        throw new KeyNotFoundException(ExceptionMessages.CannotFindAttribute);
    }

    /// <summary>
    /// Gets a list that contains a copy of all the attributes.
    /// </summary>
    /// <returns>A list of attributes. Return an empty list if there are no attributes.</returns>
    /// <remarks>The returned list is a non-live copy.</remarks>
    public IList<OpenXmlAttribute> GetAttributes()
    {
        MakeSureParsed();

        // Counted first, so that the list has room for these and no more. An element can have many more attributes
        // than are set: a row can have 13.
        var count = MCAttributeCount();

        if (ExtendedAttributesField is not null)
        {
            count += ExtendedAttributesField.Count;
        }

        foreach (var attribute in StoredAttributes)
        {
            if (attribute.HasValue)
            {
                count++;
            }
        }

        if (count == 0)
        {
            return Array.Empty<OpenXmlAttribute>();
        }

        var attributes = new List<OpenXmlAttribute>(count);
        IOpenXmlNamespaceResolver? resolver = null;

        foreach (var attribute in StoredAttributes)
        {
            if (attribute.HasValue)
            {
                var qname = attribute.Property.QName;

                resolver ??= NamespaceResolver;
                attributes.Add(new(qname, resolver.LookupPrefix(qname.Namespace.Uri) ?? string.Empty, attribute.InnerText));
            }
        }

        if (ExtendedAttributesField is not null)
        {
            attributes.AddRange(ExtendedAttributesField);
        }

        if (MCAttributes is not null)
        {
            AddMCAttributes(attributes);
        }

        return attributes;
    }

    /// <summary>
    /// Writes the attributes that <see cref="GetAttributes"/> returns, in the same order and with the same prefixes,
    /// without creating the list or an <see cref="OpenXmlAttribute"/> for each.
    /// </summary>
    internal void WriteAttributeStrings(XmlWriter xmlWriter)
    {
        MakeSureParsed();

        IOpenXmlNamespaceResolver? resolver = null;

        // Uses the text of each attribute, which doesn't create the value of one that was only loaded
        foreach (var attribute in StoredAttributes)
        {
            if (attribute.HasValue)
            {
                var qname = attribute.Property.QName;

                resolver ??= NamespaceResolver;
                xmlWriter.WriteAttributeString(resolver.LookupPrefix(qname.Namespace.Uri) ?? string.Empty, qname.Name, qname.Namespace.Uri, XmlText.Get(attribute.InnerText, this));
            }
        }

        if (ExtendedAttributesField is not null)
        {
            foreach (var attribute in ExtendedAttributesField)
            {
                xmlWriter.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, this));
            }
        }

        if (MCAttributes is not null)
        {
            // Few elements have these, so they are still listed first
            var markupCompatibilityAttributes = new List<OpenXmlAttribute>();

            AddMCAttributes(markupCompatibilityAttributes);

            foreach (var attribute in markupCompatibilityAttributes)
            {
                xmlWriter.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, this));
            }
        }
    }

    /// <summary>
    /// Sets an attribute to the specified element.
    /// If the attribute is a known attribute, the value of the attribute is set.
    /// If the attribute is an extended attribute, the 'openxmlAttribute' is added to the extended attributes list.
    /// </summary>
    /// <param name="openXmlAttribute">The attribute to be set on the element.</param>
    /// <exception cref="ArgumentNullException">Thrown when the LocalName of the "openxmlAttribute" parameter is null or empty.</exception>
    /// <exception cref="InvalidOperationException">Thrown when an attempt to set a namespace declaration is made.</exception>
    public void SetAttribute(OpenXmlAttribute openXmlAttribute)
    {
        if (string.IsNullOrEmpty(openXmlAttribute.LocalName))
        {
            throw new ArgumentOutOfRangeException(nameof(openXmlAttribute), ExceptionMessages.LocalNameIsNull);
        }

        if (openXmlAttribute.Prefix == OpenXmlElementContext.XmlnsPrefix)
        {
            throw new InvalidOperationException(ExceptionMessages.CannotSetAttribute);
        }

        MakeSureParsed();
        MarkChanged();
        if (!TrySetFixedAttribute(openXmlAttribute.QName, openXmlAttribute.Value, false))
        {
            if (openXmlAttribute.NamespaceUri == AlternateContent.MarkupCompatibilityNamespace)
            {
                if (LoadMCAttribute(openXmlAttribute.LocalName, openXmlAttribute.Value))
                {
                    return;
                }
            }

            var index = 0;

            // remove the old one if there is
            if (ExtendedAttributesField is not null)
            {
                foreach (var extendedAttibute in ExtendedAttributesField)
                {
                    if (extendedAttibute.LocalName == openXmlAttribute.LocalName &&
                        extendedAttibute.NamespaceUri == openXmlAttribute.NamespaceUri)
                    {
                        ExtendedAttributesField.RemoveAt(index);
                        break;
                    }

                    index++;
                }
            }

            ExtendedAttributesField ??= [];

            var attribute = new OpenXmlAttribute(openXmlAttribute.Prefix, openXmlAttribute.LocalName, openXmlAttribute.NamespaceUri, openXmlAttribute.Value);
            ExtendedAttributesField.Add(attribute);
        }
    }

    /// <summary>
    /// Removes the attribute from the current element.
    /// </summary>
    /// <param name="localName">The local name of the attribute.</param>
    /// <param name="namespaceUri">The namespace URI of the attribute.</param>
    /// <exception cref="ArgumentOutOfRangeException">Thrown when the localName is empty.</exception>
    public void RemoveAttribute(string localName, string? namespaceUri)
    {
        // treat null string as empty.
        namespaceUri ??= string.Empty;

        if (localName.Length == 0)
        {
            throw new ArgumentOutOfRangeException(nameof(localName), ExceptionMessages.StringIsEmpty);
        }

        RemoveAttribute(new(namespaceUri, localName));
    }

    void RemoveAttribute(in OpenXmlQualifiedName qname)
    {
        if (HasAttributes)
        {
            MarkChanged();

            // get attribute namespace ID
            var attribute = RawState.Attributes[qname];
            if (!attribute.IsNil)
            {
                attribute.Value = null;
            }
            else
            {
                var index = 0;
                if (ExtendedAttributesField is not null)
                {
                    foreach (var extendedAttribute in ExtendedAttributesField)
                    {
                        if (extendedAttribute.QName.Equals(qname))
                        {
                            ExtendedAttributesField.RemoveAt(index);
                            return;
                        }

                        index++;
                    }
                }
            }

            // try remove MC attribute
            if (qname.Namespace.Uri == AlternateContent.MarkupCompatibilityNamespace)
            {
                RemoveMCAttribute(qname.Name);
            }
        }
    }

    /// <summary>
    /// Sets a number of attributes to the element.
    /// If an attribute is a known attribute, the value of the attribute is set.
    /// If an attribute is an extended attribute, the 'openxmlAttribute' is added to the extended attributes list.
    /// </summary>
    /// <param name="openXmlAttributes">The attributes to be set on the element.</param>
    public void SetAttributes(IEnumerable<OpenXmlAttribute> openXmlAttributes)
    {
        foreach (var attribute in openXmlAttributes)
        {
            SetAttribute(attribute);
        }
    }

    /// <summary>
    /// Clears all of the attributes, including both known attributes and extended attributes.
    /// </summary>
    public void ClearAllAttributes()
    {
        MakeSureParsed();

        // clear known attributes defined in schema
        foreach (var attribute in RawState.Attributes)
        {
            attribute.Value = null;
        }

        // clear extended attributes
        ExtendedAttributesField = null;

        MCAttributes = null;
    }

    /// <summary>
    /// Adds a namespace declaration to the current node.
    /// </summary>
    /// <param name="prefix">The prefix.</param>
    /// <param name="uri">The uri.</param>
    /// <exception cref="InvalidOperationException">Thrown if the prefix is already used in the current node.</exception>
    public void AddNamespaceDeclaration(string prefix, string uri)
    {
        if (string.IsNullOrEmpty(prefix))
        {
            throw new ArgumentNullException(nameof(prefix));
        }

        if (string.IsNullOrEmpty(uri))
        {
            throw new ArgumentNullException(nameof(uri));
        }

        MakeSureParsed();
        if (NamespaceDeclField is null)
        {
            NamespaceDeclField = [];
        }
        else
        {
            foreach (var item in NamespaceDeclField)
            {
                if (item.Key == prefix)
                {
                    throw new InvalidOperationException(SR.Format(ExceptionMessages.DuplicatedPrefix, prefix));
                }
            }
        }

        NamespaceDeclField.Add(new(prefix, uri));
        MarkChanged();
    }

    /// <summary>
    /// Removes the namespace declaration for the specified prefix. Removes nothing if there is no prefix.
    /// </summary>
    /// <param name="prefix"></param>
    public void RemoveNamespaceDeclaration(string prefix)
    {
        if (string.IsNullOrEmpty(prefix))
        {
            throw new ArgumentNullException(nameof(prefix));
        }

        MakeSureParsed();
        if (NamespaceDeclField is not null)
        {
            for (var i = 0; i < NamespaceDeclField.Count; i++)
            {
                if (NamespaceDeclField[i].Key == prefix)
                {
                    NamespaceDeclField.RemoveAt(i);
                    MarkChanged();
                    return;
                }
            }
        }
    }

    /// <summary>
    /// Finds the first child element in type T.
    /// </summary>
    /// <typeparam name="T">Type of element.</typeparam>
    /// <returns>The first child element of type T or null</returns>
    public T? GetFirstChild<T>()
        where T : OpenXmlElement
        => ChildElements.First<T>();

    /// <summary>
    /// Finds the first child element of <typeparam ref="T"/> or adds a new element if it does not exist.
    /// </summary>
    /// <typeparam name="T">Type of element.</typeparam>
    /// <returns>The new or existing OpenXmlElement</returns>
    public T GetOrAddFirstChild<T>()
        where T : OpenXmlElement, new()
    {
        var child = GetFirstChild<T>();

        if (child is null)
        {
            child = new();
            AppendChild(child);
        }

        return child;
    }

    /// <summary>
    /// Gets the OpenXmlElement element that immediately precedes the current OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic ) if there is no preceding OpenXmlElement element.
    /// </summary>
    /// <returns>The OpenXmlElement element that immediately precedes the current OpenXmlElement element.</returns>
    public OpenXmlElement? PreviousSibling()
    {
        if (Parent is not OpenXmlCompositeElement parent ||
            parent.FirstChild == this)
        {
            return null;
        }

        return parent.GetChildBefore(this);
    }

    /// <summary>
    /// Gets the OpenXmlElement element with the specified type that precedes the current OpenXmlElement.
    /// Returns null (Nothing in Visual Basic) if there is no preceding OpenXmlElement element.
    /// </summary>
    /// <returns>The OpenXmlElement element with the specified type that precedes the current OpenXmlElement element.</returns>
    public T? PreviousSibling<T>()
        where T : OpenXmlElement
    {
        // Often the one next to it. Finding that is faster than also checking the type of all the ones before.
        var nearest = PreviousSibling();

        if (nearest is null or T)
        {
            return (T?) nearest;
        }

        // Children only know the one after them. So this reads them once from the first and keeps the last match,
        // where going back one at a time would start from the first again for each.
        T? previous = null;

        for (var element = Parent!.FirstChild; element is not null && element != nearest; element = element.NextSibling())
        {
            if (element is T match)
            {
                previous = match;
            }
        }

        return previous;
    }

    /// <summary>
    /// Gets the OpenXmlElement element that immediately follows the current OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic) if there is no next OpenXmlElement element.
    /// </summary>
    /// <returns>The OpenXmlElement element that immediately follows the current OpenXmlElement element.</returns>
    public OpenXmlElement? NextSibling()
    {
        var parentNode = Parent;
        if (parentNode is not null && Next != parentNode.FirstChild)
        {
            return Next;
        }

        return null;
    }

    /// <summary>
    /// Gets the OpenXmlElement element with the specified type that follows the current OpenXmlElement element.
    /// Returns null (Nothing in Visual Basic) if there is no next OpenXmlElement.
    /// </summary>
    /// <returns>The OpenXmlElement element with the specified type that follows the current OpenXmlElement element.</returns>
    public T? NextSibling<T>()
        where T : OpenXmlElement
    {
        var element = NextSibling();

        while (element is not null)
        {
            if (element is T t)
            {
                return t;
            }

            element = element.NextSibling();
        }

        return null;
    }

    /// <summary>
    /// Enumerates all of the current element's ancestors.
    /// </summary>
    /// <returns>An IEnumerable object that contains a list of the current OpenXmlElement element's ancestors.</returns>
    public IEnumerable<OpenXmlElement> Ancestors()
    {
        var ancestor = Parent;

        while (ancestor is not null)
        {
            yield return ancestor;
            ancestor = ancestor.Parent;
        }
    }

    /// <summary>
    /// Enumerates only the current element's ancestors that have the specified type.
    /// </summary>
    /// <typeparam name="T">The element type.</typeparam>
    /// <returns>An IEnumerable object that contains a list of the current OpenXmlElement element's ancestors.</returns>
    public IEnumerable<T> Ancestors<T>()
        where T : OpenXmlElement
    {
        var ancestor = Parent;

        while (ancestor is not null)
        {
            if (ancestor is T t)
            {
                yield return t;
            }

            ancestor = ancestor.Parent;
        }
    }

    /// <summary>
    /// Enumerates only the current element's children that have the specified type.
    /// </summary>
    /// <typeparam name="T">The element type.</typeparam>
    /// <returns></returns>
    public IEnumerable<T> Elements<T>()
        where T : OpenXmlElement
        // An iterator here would make a foreach a little faster. But LINQ has shortcuts for OfType, and without them
        // ToList allocates three times as much for many children, and Select followed by ToList takes longer.
        => ChildElements.OfType<T>();

    /// <summary>
    /// Enumerates all of the current element's children.
    /// </summary>
    /// <returns></returns>
    public IEnumerable<OpenXmlElement> Elements() => ChildElements;

    /// <summary>
    /// Enumerate all of the current element's descendants of type T.
    /// </summary>
    /// <typeparam name="T">The element type.</typeparam>
    /// <returns></returns>
    public IEnumerable<T> Descendants<T>()
        where T : OpenXmlElement
    {
        var element = FirstChild;

        if (element is null)
        {
            yield break;
        }

        // The elements between this one and the current one. They are kept, and not found through Parent, so that the
        // caller can remove the current element: the elements after its parent are then still found.
        Stack<OpenXmlElement>? ancestors = null;

        while (true)
        {
            if (element is T match)
            {
                yield return match;
            }

            if (element.FirstChild is { } child)
            {
                ancestors ??= new();
                ancestors.Push(element);
                element = child;
                continue;
            }

            var next = element.NextSibling();

            while (next is null)
            {
                if (ancestors is null || ancestors.Count == 0)
                {
                    yield break;
                }

                next = ancestors.Pop().NextSibling();
            }

            element = next;
        }
    }

    /// <summary>
    /// Enumerates all of the current element's descendants.
    /// </summary>
    /// <returns></returns>
    public IEnumerable<OpenXmlElement> Descendants() => Descendants<OpenXmlElement>();

    /// <summary>
    /// Enumerates all of the sibling elements that precede the current element and have the same parent as the current element.
    /// </summary>
    /// <returns>An IEnumerable object that contains a list of OpenXmlElement elements.</returns>
    public IEnumerable<OpenXmlElement> ElementsBefore()
    {
        if (Parent is not null)
        {
            var element = Parent.FirstChild;

            while (element != this && element is not null)
            {
                yield return element;

                element = element.NextSibling();
            }
        }
    }

    /// <summary>
    /// Enumerates all of the sibling elements that follow the current element and have the same parent as the current element.
    /// </summary>
    /// <returns>An IEnumerable object that contains a list of OpenXmlElement elements.</returns>
    public IEnumerable<OpenXmlElement> ElementsAfter()
    {
        if (Parent is not null)
        {
            var element = NextSibling();

            while (element is not null)
            {
                yield return element;

                element = element.NextSibling();
            }
        }
    }

    /// <summary>
    /// When overridden in a derived class, creates a duplicate of the node.
    /// </summary>
    /// <param name="deep">True to recursively clone the subtree under the specified node; false to clone only the node itself. </param>
    /// <returns>The cloned node. </returns>
    public virtual OpenXmlElement CloneNode(bool deep) => throw new NotImplementedException(ExceptionMessages.NonImplemented);

    /// <summary>
    /// Saves the current node to the specified XmlWriter.
    /// </summary>
    /// <param name="xmlWriter">The XmlWriter to which to save the current node. </param>
    public virtual void WriteTo(XmlWriter xmlWriter)
    {
        if (XmlParsed)
        {
            // check the namespace mapping defined in this node first. because till now xmlWriter don't know the mapping defined in the current node.
            var prefix = LookupPrefixLocal(NamespaceUri);

            // if not defined in the current node, try the xmlWriter
            if (string.IsNullOrEmpty(prefix))
            {
                prefix = xmlWriter.LookupPrefix(NamespaceUri);
            }

            // if xmlWriter didn't find it, it means the node is constructed by user and is not in the tree yet
            // in this case, we use the predefined prefix
            if (string.IsNullOrEmpty(prefix))
            {
                prefix = NamespaceResolver.LookupPrefix(QName.Namespace.Uri);
            }

            xmlWriter.WriteStartElement(prefix, LocalName, NamespaceUri);
            WriteAttributesTo(xmlWriter);
            WriteContentTo(xmlWriter);
            xmlWriter.WriteEndElement();
        }
        else
        {
            xmlWriter.WriteRaw(RawOuterXml);
        }
    }

    /// <summary>
    /// Appends each element from a list of elements to the end of the current element's list of child elements.
    /// </summary>
    /// <param name="newChildren">The list that contains the OpenXmlElement elements to be appended.</param>
    public void Append(IEnumerable<OpenXmlElement> newChildren)
    {
        foreach (var child in newChildren)
        {
            AppendChild(child);
        }
    }

    /// <summary>
    /// Appends an element to the end of the current element's list of child elements.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to be appended. If it is null, nothing is appended.</param>
    /// <remarks>
    /// Without this overload, a call with one element uses <see cref="Append(OpenXmlElement[])"/>, which creates an
    /// array for it. With it, <c>Append(null)</c> no longer compiles, because <c>null</c> could be an element or
    /// an array.
    /// </remarks>
    public void Append(OpenXmlElement? newChild) => AppendChild(newChild);

    /// <summary>
    /// Appends each element from an array of elements to the end of the current element's list of child elements.
    /// </summary>
    /// <param name="newChildren">The array of <see cref="OpenXmlElement"/> elements to be appended.</param>
    public void Append(params OpenXmlElement[]? newChildren)
    {
        if (newChildren is not null)
        {
            foreach (var child in newChildren)
            {
                AppendChild(child);
            }
        }
    }

    /// <summary>
    /// Appends the specified element to the end of the current element's list of child nodes.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to append.</param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was appended. </returns>
    [return: NotNullIfNotNull(nameof(newChild))]
    public virtual T? AppendChild<T>(T? newChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Inserts the specified element immediately after the specified reference element.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to insert.</param>
    /// <param name="referenceChild">The reference <see cref="OpenXmlElement"/> element. <paramref name="newChild"/> is placed after <paramref name="referenceChild"/>. </param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was inserted.</returns>
    [return: NotNullIfNotNull(nameof(newChild))]
    public virtual T? InsertAfter<T>(T? newChild, OpenXmlElement? referenceChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Inserts the specified element immediately before the specified reference element.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to insert.</param>
    /// <param name="referenceChild">The reference <see cref="OpenXmlElement"/> element. <paramref name="newChild"/> is placed before <paramref name="referenceChild"/>.</param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was inserted.</returns>
    [return: NotNullIfNotNull(nameof(newChild))]
    public virtual T? InsertBefore<T>(T? newChild, OpenXmlElement? referenceChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Inserts the specified element immediately after the current element.
    /// </summary>
    /// <param name="newElement">The new element to insert.</param>
    /// <returns>The inserted element.</returns>
    /// <exception cref="InvalidOperationException">Thrown when the parent is a null reference.</exception>
    public T InsertAfterSelf<T>(T newElement)
        where T : OpenXmlElement
    {
        if (Parent is null)
        {
            throw new InvalidOperationException(ExceptionMessages.ParentIsNull);
        }

        return Parent.InsertAfter(newElement, this);
    }

    /// <summary>
    /// Inserts the specified element immediately before the current element.
    /// </summary>
    /// <param name="newElement">The new element to insert.</param>
    /// <returns>The inserted element.</returns>
    /// <exception cref="InvalidOperationException">Thrown when the parent is a null reference.</exception>
    public T InsertBeforeSelf<T>(T newElement)
        where T : OpenXmlElement
    {
        if (Parent is null)
        {
            throw new InvalidOperationException(ExceptionMessages.ParentIsNull);
        }

        return Parent.InsertBefore(newElement, this);
    }

    /// <summary>
    /// Inserts the specified element at the specified index in the current element's list of child elements.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to insert.</param>
    /// <param name="index">The zero-based index where the element is to be inserted.</param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was inserted.</returns>
    /// <remarks>Returns <c>null</c>if <paramref name="newChild"/> equals <c>null</c>.</remarks>
    [return: NotNullIfNotNull(nameof(newChild))]
    public virtual T? InsertAt<T>(T? newChild, int index)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Inserts the specified element at the beginning of the current element's list of child elements.
    /// </summary>
    /// <param name="newChild">The <see cref="OpenXmlElement"/> element to add.</param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was added.</returns>
    [return: NotNullIfNotNull(nameof(newChild))]
    public virtual T? PrependChild<T>(T? newChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Removes the specified child element from the current element's list of child elements.
    /// </summary>
    /// <param name="oldChild">The child element to remove. </param>
    /// <returns>The element that was removed. </returns>
    [return: NotNullIfNotNull(nameof(oldChild))]
    public virtual T? RemoveChild<T>(T? oldChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Replaces a child element with another child element in the current element's list of child elements.
    /// </summary>
    /// <param name="newChild">The new child element to put in the list.</param>
    /// <param name="oldChild">The child element to replace in the list.</param>
    /// <returns>The <see cref="OpenXmlElement"/> element that was replaced.</returns>
    [return: NotNullIfNotNull(nameof(oldChild))]
    public virtual T? ReplaceChild<T>(OpenXmlElement newChild, T? oldChild)
        where T : OpenXmlElement
        => throw new InvalidOperationException(ExceptionMessages.NonCompositeNoChild);

    /// <summary>
    /// Removes all of the current element's child elements.
    /// </summary>
    public abstract void RemoveAllChildren();

    /// <summary>
    /// Remove all of the current element's child elements that are of type T.
    /// </summary>
    public void RemoveAllChildren<T>()
        where T : OpenXmlElement
    {
        // Only these have children
        if (this is not OpenXmlCompositeElement parent)
        {
            return;
        }

        OpenXmlElement? previous = null;
        var element = FirstChild;

        while (element is not null)
        {
            var next = element.NextSibling();

            if (element is T)
            {
                parent.RemoveChild(element, previous);
            }
            else
            {
                previous = element;
            }

            element = next;
        }
    }

    /// <summary>
    /// Removes the current element from its parent.
    /// </summary>
    /// <exception cref="InvalidOperationException">Thrown when the parent is a null reference.</exception>
    public void Remove()
    {
        if (Parent is null)
        {
            throw new InvalidOperationException(ExceptionMessages.ParentIsNull);
        }

        Parent.RemoveChild(this);
    }

    /// <summary>
    /// Determines if the current element appears after a specified element in document order.
    /// </summary>
    /// <param name="element">The element to compare for order.</param>
    /// <returns>Returns true if the current element appears after the specified element in document order; otherwise returns false.</returns>
    public bool IsAfter(OpenXmlElement element) => GetOrder(this, element) == ElementOrder.After;

    /// <summary>
    /// Determines if the current element appears before a specified element in document order.
    /// </summary>
    /// <param name="element">The element to compare for order.</param>
    /// <returns>Returns true if the current element appears before the specified element in document order; otherwise returns false.</returns>
    public bool IsBefore(OpenXmlElement element) => GetOrder(this, element) == ElementOrder.Before;

    enum ElementOrder
    {
        Same, // same element
        Before,
        After,
        NotInSameTree,
    }

    /// <summary>
    /// Gets the order of the two specified elements in document order.
    /// </summary>
    /// <param name="element1">The first element to compare for order.</param>
    /// <param name="element2">The second element to compare for order.</param>
    /// <returns></returns>
    static ElementOrder GetOrder(OpenXmlElement element1, OpenXmlElement element2)
    {
        if (element1.Parent is null && element2.Parent is null)
        {
            return ElementOrder.NotInSameTree;
        }

        if (ReferenceEquals(element1.Parent, element2.Parent))
        {
            return GetSiblingOrder(element1, element2);
        }

        var element1Ancestors = new Stack<OpenXmlElement>();
        var element2Ancestors = new Stack<OpenXmlElement>();

        element1Ancestors.Push(element1);
        element2Ancestors.Push(element2);

        foreach (var ancestor in element1.Ancestors())
        {
            element1Ancestors.Push(ancestor);
        }

        foreach (var ancestor in element2.Ancestors())
        {
            element2Ancestors.Push(ancestor);
        }

        var thisAncestor = element1Ancestors.Pop();
        var targetAncestor = element2Ancestors.Pop();

        if (thisAncestor == targetAncestor)
        {
            while (element1Ancestors.Count > 0 && element2Ancestors.Count > 0)
            {
                thisAncestor = element1Ancestors.Pop();
                targetAncestor = element2Ancestors.Pop();

                var order = GetSiblingOrder(thisAncestor, targetAncestor);

                if (order != ElementOrder.Same)
                {
                    return order;
                }
            }

            // case: one is ancestor of another
            if (element1Ancestors.Count == 0)
            {
                return ElementOrder.Before;
            }

            return ElementOrder.After;
        }

        // case: not in same tree
        return ElementOrder.NotInSameTree;
    }

    static ElementOrder GetSiblingOrder(OpenXmlElement element1, OpenXmlElement element2)
    {
        Debug.Assert(element1.Parent == element2.Parent);

        if (element1 == element2)
        {
            return ElementOrder.Same;
        }

        var element = element1.NextSibling();

        while (element is not null)
        {
            if (ReferenceEquals(element, element2))
            {
                // element1 before element2
                return ElementOrder.Before;
            }

            element = element.NextSibling();
        }

#if DEBUG
        element = element1.PreviousSibling();

        while (element is not null)
        {
            if (ReferenceEquals(element, element2))
            {
                break;
            }

            element = element.PreviousSibling();
        }

        Debug.Assert(element == element2);
#endif
        return ElementOrder.After;
    }

    private protected virtual void WriteAttributesTo(XmlWriter xmlWriter)
    {
        // write the namespace declaration first, so the inner attribute will get the right prefix
        if (NamespaceDeclField is not null)
        {
            foreach (var item in NamespaceDeclField)
            {
                xmlWriter.WriteAttributeString(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value);
            }
        }

        if (XmlParsed && HasAttributes)
        {
            foreach (var attribute in ParsedState.Attributes)
            {
                if (attribute.HasValue)
                {
                    var ns = attribute.Property.QName.Namespace.Uri;
                    var prefix = string.Empty;

                    if (!string.IsNullOrEmpty(ns))
                    {
                        prefix = xmlWriter.LookupPrefix(ns);
                        if (string.IsNullOrEmpty(prefix))
                        {
                            prefix = NamespaceResolver.LookupPrefix(attribute.Property.QName.Namespace.Uri);
                        }
                    }

                    xmlWriter.WriteStartAttribute(prefix, attribute.Property.QName.Name, ns);
                    xmlWriter.WriteString(XmlText.Get(attribute.InnerText, this));
                    xmlWriter.WriteEndAttribute();
                }
            }

            foreach (var attribute in ExtendedAttributes)
            {
                xmlWriter.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, XmlText.Get(attribute.Value, this));
            }

            WriteMCAttribute(xmlWriter);
        }
    }

    #endregion

    #region internal methods

    /// <summary>
    /// Saves all of the children of the current node to the specified XmlWriter.
    /// </summary>
    /// <param name="w">The XmlWriter at which to save the child nodes. </param>
    internal abstract void WriteContentTo(XmlWriter w);

    private protected virtual bool StrictTranslateAttribute(in OpenXmlQualifiedName qname, string? value) => TrySetFixedAttribute(qname, value, false);

    /// <summary>
    /// Attempts to set the attribute to a known attribute.
    /// </summary>
    /// <param name="qname"></param>
    /// <param name="value"></param>
    /// <param name="strictRelationshipFound"></param>
    /// <returns>true if the attribute is a known attribute.</returns>
    private protected virtual bool TrySetFixedAttribute(in OpenXmlQualifiedName qname, string? value, bool strictRelationshipFound)
    {
        var attributes = Metadata.Attributes;

        if (attributes.Length == 0)
        {
            return false;
        }

        if (strictRelationshipFound)
        {
            return StrictTranslateAttribute(qname, value);
        }

        var index = AttributeCollection.IndexOf(attributes, qname);

        if (index < 0)
        {
            return false;
        }

        var data = attributeData ??= AttributeCollection.CreateData(attributes);

        // The text is all that is kept until something asks for the value
        if (value is not null && data[index] is null or string)
        {
            data[index] = value;
        }
        else
        {
            var attribute = new AttributeCollection(attributes, data)[index];
            attribute.InnerText = value;
        }

        return true;
    }

    // The context is found once for everything that is read, and passed on. Each element asking for its own means
    // walking up to the root, which gets slower the deeper the element is.
    internal virtual void LoadAttributes(XmlReader xmlReader, OpenXmlElementContext? context)
    {
        Debug.Assert(xmlReader.NodeType == XmlNodeType.Element);

        // read attributes
        if (xmlReader.HasAttributes)
        {
            var convertingReader = (XmlConvertingReader) xmlReader;

            while (xmlReader.MoveToNextAttribute())
            {
                if (!TrySetFixedAttribute(new(xmlReader.NamespaceURI, xmlReader.LocalName), xmlReader.Value, convertingReader.IsStrictAttribute))
                {
                    if (xmlReader.NamespaceURI == AlternateContent.MarkupCompatibilityNamespace)
                    {
                        if (LoadMCAttribute(xmlReader.LocalName, xmlReader.Value))
                        {
                            continue;
                        }

                        // if we cannot recognize the local name with the mc prefix, load it as extended properties
                    }

                    // a attribute is (xmlns:nnn=".....")
                    // bool attributeIsXmlnsDefination = this.IsXmlnsUri(xmlReader.NamespaceURI);
                    var attributeIsXmlnsDefination = xmlReader.NamespaceURI == OpenXmlElementContext.XmlnsUri;

                    if (!attributeIsXmlnsDefination)
                    {
                        // do not add xmlns:x="...." as attribute
                        ExtendedAttributesField ??= [];

                        ExtendedAttributesField.Add(new(xmlReader.Prefix, xmlReader.LocalName, xmlReader.NamespaceURI, xmlReader.Value));
                    }
                    else
                    {
                        // don't add declaration for case like xmlns="global namespace uri"
                        if (!string.IsNullOrEmpty(xmlReader.Prefix))
                        {
                            NamespaceDeclField ??= [];

                            NamespaceDeclField.Add(new(xmlReader.LocalName, xmlReader.Value));
                        }
                    }
                }
            }

            RemoveAttributesBasedonMC(context);

            // Most only have their text now, which counts as loaded. A value that was there before, or that was created
            // for an attribute without text, was changed by setting its text.
            if (attributeData is not null)
            {
                foreach (var attribute in attributeData)
                {
                    (attribute as OpenXmlSimpleType)?.MarkAsLoaded();
                }
            }

            McAttributesFiled?.MarkAsLoaded();

            // Moves the reader back to the element node.
            xmlReader.MoveToElement();
        }
    }

    /// <summary>
    /// Reads MC attributes from the xmlReader and than pushes MC Context on needed.
    /// This xmlReader will keeps on the element start after this method.
    /// </summary>
    /// <param name="xmlReader">This method screen all attribute from xmlReader, and then set the xmlReader back to the element start.</param>
    /// <param name="context">The context of what is being loaded.</param>
    /// <returns>Returns true if a MCAttributes is pushed.</returns>
    private protected bool PushMcContext(XmlReader xmlReader, OpenXmlElementContext? context)
    {
        Debug.Assert(xmlReader.NodeType == XmlNodeType.Element);

        if (context is { MCSettings.ProcessMode: not MarkupCompatibilityProcessMode.NoProcess })
        {
            context.MCContext.LookupNamespaceDelegate = xmlReader.LookupNamespace;

            var mcAttributes = LoadMCAttribute(xmlReader);

            if (mcAttributes is not null)
            {
                context.MCContext.PushMCAttributes(mcAttributes);
                if (context.ACBlockLevel == 0)
                {
                    CheckMustUnderstandAttr(xmlReader, mcAttributes, context.MCSettings);
                }

                return true;
            }
        }

        return false;
    }

    private protected static void PopMcContext(OpenXmlElementContext? context)
    {
        if (context is { MCSettings.ProcessMode: not MarkupCompatibilityProcessMode.NoProcess })
        {
            context.MCContext.PopMCAttributes();
        }
    }

    /// <summary>
    /// If this is a normal node, check <c>mustunderstand</c> attribute at load time
    /// </summary>
    /// <param name="reader">The XmlReader.</param>
    /// <param name="mcAttributes">The MarkupCompatibilityAttributes.</param>
    /// <param name="mcSettings">The MarkupCompatibilityProcessSettings.</param>
    private protected void CheckMustUnderstandAttr(XmlReader reader, MarkupCompatibilityAttributes mcAttributes, MarkupCompatibilityProcessSettings mcSettings)
    {
        Debug.Assert(mcSettings.ProcessMode != MarkupCompatibilityProcessMode.NoProcess);

        if (mcAttributes.MustUnderstand is not null && !string.IsNullOrEmpty(mcAttributes.MustUnderstand.Value))
        {
            var resolver = NamespaceResolver;
            var prefixes = MCContext.GetPrefixes(mcAttributes.MustUnderstand.Value);

            foreach (var prefix in prefixes)
            {
                var uri = reader.LookupNamespace(prefix);

                if (uri is null)
                {
                    throw new InvalidMCContentException(SR.Format(ExceptionMessages.UnknowMCContent, mcAttributes.MustUnderstand.Value));
                }

                var ns = new OpenXmlNamespace(uri);

                if (resolver.HasVersion(ns, mcSettings.TargetFileFormatVersions))
                {
                    continue;
                }

                throw new NamespaceNotUnderstandException(SR.Format(ExceptionMessages.NsNotUnderStand, prefix));
            }
        }
    }

    /// <summary>
    /// If this is a node in ACB, check <c>mustunderstand</c> after load
    /// </summary>
    internal void CheckMustUnderstandAttr(OpenXmlElementContext? context)
    {
        if (MCAttributes is null || context is null || context.MCSettings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess)
        {
            return;
        }

        if (MCAttributes.MustUnderstand is not null && !string.IsNullOrEmpty(MCAttributes.MustUnderstand.Value))
        {
            var resolver = NamespaceResolver;
            var prefixes = MCContext.GetPrefixes(MCAttributes.MustUnderstand.Value);

            foreach (var prefix in prefixes)
            {
                var uri = LookupNamespace(prefix);

                if (uri is null)
                {
                    throw new InvalidMCContentException(SR.Format(ExceptionMessages.UnknowMCContent, MCAttributes.MustUnderstand.Value));
                }

                var ns = new OpenXmlNamespace(uri);

                if (resolver.HasVersion(ns, context.MCSettings.TargetFileFormatVersions))
                {
                    continue;
                }

                throw new NamespaceNotUnderstandException(SR.Format(ExceptionMessages.NsNotUnderStand, prefix));
            }
        }

        foreach (var child in ChildElements)
        {
            child.CheckMustUnderstandAttr(context);
        }
    }

    internal void Load(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context)
    {
        switch (loadMode)
        {
            case OpenXmlLoadMode.Full:
                Populate(xmlReader, loadMode, context);
                break;

            case OpenXmlLoadMode.Lazy:
                if (context is not null && xmlReader.Depth < OpenXmlElementContext.LazySteps)
                {
                    Populate(xmlReader, loadMode, context);
                }
                else
                {
                    LazyLoad(xmlReader, context);
                }

                break;
        }
    }

    internal virtual void MakeSureParsed()
    {
        if (XmlParsed)
        {
            return;
        }

        ParseXml();

        // Set raw outer xml to empty to indicate that it passed
        RawOuterXml = string.Empty;
    }

    private protected virtual void LazyLoad(XmlReader xmlReader, OpenXmlElementContext? context) => RawOuterXml = xmlReader.ReadOuterXml();

    private protected abstract void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context);

    void ParseXml()
    {
        Debug.Assert(!XmlParsed);

        if (string.IsNullOrEmpty(RawOuterXml))
        {
            return;
        }

        using var xmlReader = CreateXmlReader();
        // move the reader to the start of the element.
        xmlReader.Read();

        // Skip any whitespace
        while (xmlReader.NodeType == XmlNodeType.Whitespace)
        {
            xmlReader.Skip();
        }

        var context = OpenXmlElementContext;

        Populate(xmlReader, context?.LoadMode ?? OpenXmlLoadMode.Full, context);
    }

    private protected XmlReader CreateXmlReader() => CreateXmlReader(RawOuterXml);

    private protected XmlReader CreateXmlReader(string outerXml)
    {
        // This StringReader should not be in a using statement, because it is passed to XmlConvertingReaderFactory
        // and we delegate the responsibility of disposing to XmlConvertingReader.
        // We do not want the using statement here, as we risk this exception being thrown: System.ObjectDisposedException Cannot read from a closed TextReader.
        var stringReader = new StringReader(outerXml);
        var context = OpenXmlElementContext;

        if (context is not null)
        {
            context.XmlReaderSettings.DtdProcessing = DtdProcessing.Prohibit; // set to prohibit explicitly for security fix
            return XmlConvertingReaderFactory.Create(stringReader, NamespaceResolver, context.XmlReaderSettings);
        }

        return XmlConvertingReaderFactory.Create(stringReader, NamespaceResolver, OpenXmlElementContext.CreateDefaultXmlReaderSettings());
    }

    internal OpenXmlElement ElementFactory(XmlReader xmlReader)
        => xmlReader.NodeType switch
        {
            XmlNodeType.Element => CreateElement(new(xmlReader.NamespaceURI, xmlReader.LocalName), xmlReader.Prefix, (xmlReader as XmlConvertingReader)?.NamespaceResolver),
            XmlNodeType.Comment or XmlNodeType.ProcessingInstruction or XmlNodeType.XmlDeclaration => new OpenXmlMiscNode(xmlReader.NodeType),
            XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace => new OpenXmlMiscNode(xmlReader.NodeType),
            _ => throw new InvalidOperationException(),
        };

    internal OpenXmlElement CreateElement(in OpenXmlQualifiedName qname, string prefix)
        => CreateElement(qname, prefix, null);

    /// <summary>
    /// Sets the metadata of this element, so that it doesn't have to walk up to the root to find it. The element must
    /// already have its parent, because finding it that way has to give the same metadata.
    /// </summary>
    internal void SeedMetadata(IElementMetadataFactoryFeature factory)
        => metadata ??= factory.GetMetadata(this);

    // Called for every element that is read, which has the resolver of its reader. Without one, the element has to
    // walk up to the root to find it.
    OpenXmlElement CreateElement(in OpenXmlQualifiedName qname, string prefix, IOpenXmlNamespaceResolver? resolver)
    {
        var newElement = default(OpenXmlElement);

        if ((resolver ?? NamespaceResolver).IsKnown(qname.Namespace))
        {
            newElement = ElementFactory(qname) ?? StandardShapes.Create(this, qname);

            // try AlternateContent
            if (newElement is null && AlternateContent.ElementQName.Equals(qname))
            {
                newElement = new AlternateContent();
            }
        }

        newElement ??= new OpenXmlUnknownElement(qname, prefix);

        return newElement;
    }

    internal virtual OpenXmlElement? ElementFactory(in OpenXmlQualifiedName qname) => Metadata.Children.Create(qname);

    internal virtual T CloneImp<T>(bool deep)
        where T : OpenXmlElement, new()
    {
        // It is the same for all elements of a type, and finding it takes longer than copying it
        var element = new T
        {
            metadata = metadata
        };
        element.CopyAttributes(this);

        if (deep)
        {
            element.CopyChildren(this, deep);
        }

        return element;
    }

    // Copy attributes including Attributes, ExtendedAttributes, MCAttributes from the container.
    private protected void CopyAttributes(OpenXmlElement container)
    {
        if (container.HasAttributes)
        {
            if (container.ExtendedAttributesField is not null)
            {
                ExtendedAttributesField = [.. container.ExtendedAttributesField];
            }

            // Copy Attributes. Room for them is only made here when there is one to copy, because an element can have
            // attributes without any of those in its schema. Both elements are of the same type, so the values are at
            // the same places.
            if (container.attributeData is { } source)
            {
                for (var i = 0; i < source.Length; i++)
                {
                    var value = source[i];

                    if (value is null)
                    {
                        continue;
                    }

                    attributeData ??= new object?[source.Length];
                    attributeData[i] = value is OpenXmlSimpleType simpleType ? simpleType.Clone() : value;
                }
            }

            // Copy MCAttributes
            if (container.MCAttributes is not null)
            {
                MCAttributes = CloneMCAttributes(container.MCAttributes);
                Debug.Assert(MCAttributes is not null);
            }
        }

        if (container.NamespaceDeclField is not null)
        {
            NamespaceDeclField = [.. container.NamespaceDeclField];
        }
    }

    // Clone the source MCAttributes and returns the copy
    // Remark: If properties of MCAttributes are changed,
    // this method should be modified up-to-date.
    static MarkupCompatibilityAttributes CloneMCAttributes(MarkupCompatibilityAttributes source)
    {
        var target = new MarkupCompatibilityAttributes();

        if (source.Ignorable is not null)
        {
            target.Ignorable = (StringValue) source.Ignorable.Clone();
        }

        if (source.MustUnderstand is not null)
        {
            target.MustUnderstand = (StringValue) source.MustUnderstand.Clone();
        }

        if (source.PreserveAttributes is not null)
        {
            target.PreserveAttributes = (StringValue) source.PreserveAttributes.Clone();
        }

        if (source.PreserveElements is not null)
        {
            target.PreserveElements = (StringValue) source.PreserveElements.Clone();
        }

        if (source.ProcessContent is not null)
        {
            target.ProcessContent = (StringValue) source.ProcessContent.Clone();
        }

        return target;
    }

    // Copy child elements from the container.
    internal void CopyChildren(OpenXmlElement container, bool deep)
    {
        if (this is not OpenXmlCompositeElement clone)
        {
            return;
        }

        for (var child = container.FirstChild; child is not null; child = child.NextSibling())
        {
            // This element was just created, so there is nothing yet that AppendChild would have to tell
            clone.AddANode(child.CloneNode(deep));
        }
    }

    /// <summary>
    /// Gets a value that indicates the version in which the current element was introduced.
    /// For strong typed element, the return value will be generated according to the schema.
    /// For <see cref="OpenXmlUnknownElement"/>, always returns <c>false</c>
    /// For <see cref="OpenXmlMiscNode"/>, always returns <c>true</c>
    /// </summary>
    internal FileFormatVersions InitialVersion => Metadata.Availability;

    #endregion

    #region annotations

    /// <summary>
    /// Adds an object to the current OpenXmlElement element's list of annotations.
    /// </summary>
    /// <param name="annotation">The annotation to add to the current OpenXmlElement element.</param>
    public void AddAnnotation(object annotation) => Features.GetRequired<AnnotationsFeature>().AddAnnotation(annotation);

    /// <summary>
    /// Get the first annotation object of the specified type from the current OpenXmlElement element.
    /// </summary>
    /// <typeparam name="T">The type of the annotation to retrieve.</typeparam>
    /// <returns>The first annotation object of the specified type.</returns>
    public T? Annotation<T>()
        where T : class => Features.GetRequired<AnnotationsFeature>().Annotation<T>();

    /// <summary>
    /// Get the first annotation object of the specified type from the current OpenXmlElement element.
    /// </summary>
    /// <param name="type">The type of the annotation to retrieve.</param>
    /// <returns>The first annotation object with the specified type.</returns>
    public object? Annotation(Type type) => Features.GetRequired<AnnotationsFeature>().Annotation(type);

    /// <summary>
    /// Gets a collection of annotations with the specified type for the current OpenXmlElement element.
    /// </summary>
    /// <typeparam name="T">The type of the annotations to retrieve.</typeparam>
    /// <returns>An IEnumerable(T) object that contains the annotations for current OpenXmlElement element.</returns>
    public IEnumerable<T> Annotations<T>()
        where T : class => Features.GetRequired<AnnotationsFeature>().Annotations<T>();

    /// <summary>
    /// Gets a collection of annotations with the specified type for the current OpenXmlElement element.
    /// </summary>
    /// <param name="type">The type of the annotations to retrieve.</param>
    /// <returns>An IEnumerable(T) object that contains the annotations for the current OpenXmlElement element.</returns>
    public IEnumerable<object> Annotations(Type type) => Features.GetRequired<AnnotationsFeature>().Annotations(type);

    /// <summary>
    /// Removes the annotations with the specified type from the current OpenXmlElement element.
    /// </summary>
    /// <typeparam name="T">The type of the annotations to remove.</typeparam>
    public void RemoveAnnotations<T>()
        where T : class => Features.GetRequired<AnnotationsFeature>().RemoveAnnotations<T>();

    /// <summary>
    /// Removes the annotations of the specified type from the current OpenXmlElement element.
    /// </summary>
    /// <param name="type">The type of the annotations to remove.</param>
    public void RemoveAnnotations(Type type) => Features.GetRequired<AnnotationsFeature>().RemoveAnnotations(type);

    #endregion

#pragma warning disable CA1033 // Interface methods should be callable by child types
    /// <summary>
    /// Returns an enumerator that iterates through the child collection.
    /// </summary>
    /// <returns>An IEnumerator object that can be used to iterate through the child collection. </returns>
    IEnumerator<OpenXmlElement> IEnumerable<OpenXmlElement>.GetEnumerator() => ChildElements.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => ChildElements.GetEnumerator();
#pragma warning restore CA1033 // Interface methods should be callable by child types

    #region ICloneable Members

    /// <summary>
    /// Creates a duplicate of the current node.
    /// </summary>
    /// <remarks>
    /// Cloning an OpenXmlNode copies all attributes and their values, including those generated by the XML processor to represent defaulted attributes. This method recursively clones the node and the subtree underneath it.
    /// Cloning is equivalent to calling CloneNode(true).
    /// </remarks>
    /// <returns>The cloned node.</returns>
    public object Clone() => CloneNode(true);

    #endregion

    #region internal and private methods

    /// <summary>
    /// Indicates whether the specified namespace uri equals @"http://www.w3.org/2000/xmlns/".
    /// </summary>
    /// <param name="nsUri">The namespace uri.</param>
    /// <returns>True if nsUri == @"http://www.w3.org/2000/xmlns/".</returns>
    internal bool IsXmlnsUri(string nsUri)
    {
        if (OpenXmlElementContext is not null)
        {
            return OpenXmlElementContext.IsXmlnsUri(nsUri);
        }

        return nsUri == OpenXmlElementContext.XmlnsUri;
    }

    /// <summary>
    /// Returns true when the specified element is not an OpenXmlUnknownElement and it is not an OpenXmlMiscNode.
    /// </summary>
    /// <param name="element"></param>
    /// <returns></returns>
    internal static bool IsKnownElement(OpenXmlElement element)
    {
        if (element is not (OpenXmlUnknownElement or OpenXmlMiscNode))
        {
            // must be composite element or leaf element.
            Debug.Assert(element is OpenXmlCompositeElement or OpenXmlLeafElement);
            return true;
        }

        return false;
    }

    bool ValidOuterXml(string outerXml, string namespaceURI, string localName)
    {
        using var xmlReader = CreateXmlReader(outerXml);
        // Skip the leading whitespace since OpenXmlElement ignores the Whitespace NodeType.
        do
        {
            if (xmlReader.Read())
            {
                if (xmlReader.NodeType == XmlNodeType.Element)
                {
                    return string.Equals(namespaceURI, xmlReader.NamespaceURI, StringComparison.Ordinal) && string.Equals(localName, xmlReader.LocalName, StringComparison.Ordinal);
                }
            }
        } while (xmlReader.NodeType == XmlNodeType.Whitespace);

        return false;
    }

    #endregion

    #region MC Staffs

    /// <summary>
    /// Gets or sets the markup compatibility attributes. Returns null if no markup compatibility attributes are defined for the current element.
    /// </summary>
    public MarkupCompatibilityAttributes? MCAttributes
    {
        get
        {
            MakeSureParsed();
            return McAttributesFiled;
        }

        set
        {
            MakeSureParsed();
            McAttributesFiled = value;
            MarkChanged();
        }
    }

    bool LoadMCAttribute(string localName, string? value)
    {
        // Do not call this.MCAttributes as this method is called on xml parsing.
        McAttributesFiled ??= new();

        if (string.Equals(localName, MCConsts.Ignorable, StringComparison.Ordinal))
        {
            McAttributesFiled.Ignorable = value;
            return true;
        }

        if (string.Equals(localName, MCConsts.ProcessContent, StringComparison.Ordinal))
        {
            McAttributesFiled.ProcessContent = value;
            return true;
        }

        if (string.Equals(localName, MCConsts.PreserveElements, StringComparison.Ordinal))
        {
            McAttributesFiled.PreserveElements = value;
            return true;
        }

        if (string.Equals(localName, MCConsts.PreserveAttributes, StringComparison.Ordinal))
        {
            McAttributesFiled.PreserveAttributes = value;
            return true;
        }

        if (string.Equals(localName, MCConsts.MustUnderstand, StringComparison.Ordinal))
        {
            McAttributesFiled.MustUnderstand = value;
            return true;
        }

        return false;
    }

    /// <summary>
    /// Loads the MC attributes from the xmlReader.
    /// This xmlReader will keeps on the element start after this method.
    /// </summary>
    /// <param name="xmlReader">This method screen all attribute from xmlReader, and then set the xmlReader back to the element start.</param>
    static MarkupCompatibilityAttributes? LoadMCAttribute(XmlReader xmlReader)
    {
        var mcAttributes = default(MarkupCompatibilityAttributes);

        if (xmlReader.HasAttributes)
        {
            while (xmlReader.MoveToNextAttribute())
            {
                if (xmlReader.NamespaceURI == AlternateContent.MarkupCompatibilityNamespace)
                {
                    switch (xmlReader.LocalName)
                    {
                        case MCConsts.Ignorable:
                            mcAttributes ??= new();

                            mcAttributes.Ignorable = xmlReader.Value;
                            break;
                        case MCConsts.ProcessContent:
                            mcAttributes ??= new();

                            mcAttributes.ProcessContent = xmlReader.Value;
                            break;
                        case MCConsts.PreserveElements:
                            mcAttributes ??= new();

                            mcAttributes.PreserveElements = xmlReader.Value;
                            break;
                        case MCConsts.PreserveAttributes:
                            mcAttributes ??= new();

                            mcAttributes.PreserveAttributes = xmlReader.Value;
                            break;
                        case MCConsts.MustUnderstand:
                            mcAttributes ??= new();

                            mcAttributes.MustUnderstand = xmlReader.Value;
                            break;
                    }
                }
            }

            // Moves the reader back to the element node.
            xmlReader.MoveToElement();
        }

        return mcAttributes;
    }

    bool RemoveMCAttribute(string localName)
    {
        if (MCAttributes is null)
        {
            return false;
        }

        if (string.Equals(localName, MCConsts.Ignorable, StringComparison.Ordinal))
        {
            MCAttributes.Ignorable = null;
            return true;
        }

        if (string.Equals(localName, MCConsts.ProcessContent, StringComparison.Ordinal))
        {
            MCAttributes.ProcessContent = null;
            return true;
        }

        if (string.Equals(localName, MCConsts.PreserveElements, StringComparison.Ordinal))
        {
            MCAttributes.PreserveElements = null;
            return true;
        }

        if (string.Equals(localName, MCConsts.PreserveAttributes, StringComparison.Ordinal))
        {
            MCAttributes.PreserveAttributes = null;
            return true;
        }

        if (string.Equals(localName, MCConsts.MustUnderstand, StringComparison.Ordinal))
        {
            MCAttributes.MustUnderstand = null;
            return true;
        }

        return false;
    }

    /// <summary>
    /// Adds the MC attributes to the "attributes" collection.
    /// </summary>
    /// <param name="attributes"></param>
    void AddMCAttributes(List<OpenXmlAttribute> attributes)
    {
        var mcPrefix = LookupPrefix(AlternateContent.MarkupCompatibilityNamespace);

        if (mcPrefix.IsNullOrEmpty())
        {
            mcPrefix = MCPrefix;
        }

        if (MCAttributes is null)
        {
            return;
        }

        if (MCAttributes.Ignorable is not null)
        {
            attributes.Add(new(mcPrefix, "Ignorable", AlternateContent.MarkupCompatibilityNamespace, MCAttributes.Ignorable));
        }

        if (MCAttributes.ProcessContent is not null)
        {
            attributes.Add(new(mcPrefix, "ProcessContent", AlternateContent.MarkupCompatibilityNamespace, MCAttributes.ProcessContent));
        }

        if (MCAttributes.PreserveElements is not null)
        {
            attributes.Add(new(mcPrefix, "PreserveElements", AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveElements));
        }

        if (MCAttributes.PreserveAttributes is not null)
        {
            attributes.Add(new(mcPrefix, "PreserveAttributes", AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveAttributes));
        }

        if (MCAttributes.MustUnderstand is not null)
        {
            attributes.Add(new(mcPrefix, "MustUnderstand", AlternateContent.MarkupCompatibilityNamespace, MCAttributes.MustUnderstand));
        }
    }

    /// <summary>
    /// Finds the corresponding MC attribute from the attribute name.
    /// </summary>
    /// <param name="localName"></param>
    /// <returns></returns>
    OpenXmlAttribute GetMCAttribute(string localName)
    {
        if (MCAttributes is null)
        {
            throw new KeyNotFoundException(ExceptionMessages.CannotFindAttribute);
        }

        var mcPrefix = LookupPrefix(AlternateContent.MarkupCompatibilityNamespace);
        if (mcPrefix.IsNullOrEmpty())
        {
            mcPrefix = MCPrefix;
        }

        if (string.Equals(localName, MCConsts.Ignorable, StringComparison.Ordinal))
        {
            return new(mcPrefix, localName, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.Ignorable);
        }

        if (string.Equals(localName, MCConsts.ProcessContent, StringComparison.Ordinal))
        {
            return new(mcPrefix, localName, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.ProcessContent);
        }

        if (string.Equals(localName, MCConsts.PreserveElements, StringComparison.Ordinal))
        {
            return new(mcPrefix, localName, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveElements);
        }

        if (string.Equals(localName, MCConsts.PreserveAttributes, StringComparison.Ordinal))
        {
            return new(mcPrefix, localName, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveAttributes);
        }

        if (string.Equals(localName, MCConsts.MustUnderstand, StringComparison.Ordinal))
        {
            return new(mcPrefix, localName, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.MustUnderstand);
        }

        throw new KeyNotFoundException(ExceptionMessages.CannotFindAttribute);
    }

    void WriteMCAttribute(XmlWriter xmlWriter)
    {
        if (MCAttributes is null)
        {
            return;
        }

        var mcPrefix = xmlWriter.LookupPrefix(AlternateContent.MarkupCompatibilityNamespace);
        if (string.IsNullOrEmpty(mcPrefix))
        {
            mcPrefix = MCPrefix;
        }

        if (MCAttributes.Ignorable is not null)
        {
            xmlWriter.WriteAttributeString(mcPrefix, MCConsts.Ignorable, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.Ignorable);
        }

        if (MCAttributes.ProcessContent is not null)
        {
            xmlWriter.WriteAttributeString(mcPrefix, MCConsts.ProcessContent, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.ProcessContent);
        }

        if (MCAttributes.PreserveElements is not null)
        {
            xmlWriter.WriteAttributeString(mcPrefix, MCConsts.PreserveElements, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveElements);
        }

        if (MCAttributes.PreserveAttributes is not null)
        {
            xmlWriter.WriteAttributeString(mcPrefix, MCConsts.PreserveAttributes, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.PreserveAttributes);
        }

        if (MCAttributes.MustUnderstand is not null)
        {
            xmlWriter.WriteAttributeString(mcPrefix, MCConsts.MustUnderstand, AlternateContent.MarkupCompatibilityNamespace, MCAttributes.MustUnderstand);
        }
    }

    string MCPrefix
    {
        get
        {
            var result = Features.Get<IOpenXmlNamespaceResolver>()?.LookupPrefix(AlternateContent.MarkupCompatibilityNamespace);

            return result.IsNullOrEmpty() ? "mc" : result;
        }
    }

    int MCAttributeCount()
    {
        if (MCAttributes is null)
        {
            return 0;
        }

        var ret = 0;
        if (MCAttributes.Ignorable is not null)
        {
            ret++;
        }

        if (MCAttributes.ProcessContent is not null)
        {
            ret++;
        }

        if (MCAttributes.PreserveElements is not null)
        {
            ret++;
        }

        if (MCAttributes.PreserveAttributes is not null)
        {
            ret++;
        }

        if (MCAttributes.MustUnderstand is not null)
        {
            ret++;
        }

        return ret;
    }

    void RemoveAttributesBasedonMC(OpenXmlElementContext? context)
    {
        if (context is null ||
            context.MCSettings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess)
        {
            return;
        }

        if (!context.MCContext.HasIgnorable())
        {
            return;
        }

        foreach (var attribute in StoredAttributes)
        {
            if (attribute.HasValue)
            {
                var action = context.MCContext.GetAttributeAction(attribute.Property.QName, context.MCSettings.TargetFileFormatVersions);

                if (action == AttributeAction.Ignore)
                {
                    attribute.Value = null;
                }
            }
        }

        if (ExtendedAttributesField is not null)
        {
            var tobeRemoved = new List<OpenXmlAttribute>();

            foreach (var attribute in ExtendedAttributesField)
            {
                var action = context.MCContext.GetAttributeAction(attribute.QName, context.MCSettings.TargetFileFormatVersions);
                if (action == AttributeAction.Ignore)
                {
                    tobeRemoved.Add(attribute);
                }
            }

            foreach (var attr in tobeRemoved)
            {
                ExtendedAttributesField.Remove(attr);
            }
        }
    }

    internal string? LookupNamespaceLocal(string prefix)
    {
        if (NamespaceDeclField is not null)
        {
            // ReSharper disable once ForCanBeConvertedToForeach
            for (var i = 0; i < NamespaceDeclField.Count; i++)
            {
                if (NamespaceDeclField[i].Key == prefix)
                {
                    return NamespaceDeclField[i].Value;
                }
            }
        }

        return null;
    }

    internal string? LookupPrefixLocal(string uri)
    {
        if (NamespaceDeclField is not null)
        {
            foreach (var item in NamespaceDeclField)
            {
                if (item.Value == uri)
                {
                    return item.Key;
                }
            }
        }

        return null;
    }

    /// <summary>
    /// Resolves the namespace prefix in the context of the current node.
    /// </summary>
    /// <param name="prefix">The prefix to resolve.</param>
    /// <returns>The resolved namespace. Returns null (Nothing in Visual Basic) if the prefix cannot be resolved.</returns>
    public string? LookupNamespace(string prefix)
    {
        // first, lookup whether the prefix is defined on itself and any ancestor elements.
        var node = this;

        while (node is not null)
        {
            var ret = node.LookupNamespaceLocal(prefix);
            if (!string.IsNullOrEmpty(ret))
            {
                return ret;
            }

            node = node.Parent;
        }

        return null;
    }

    /// <summary>
    /// Finds the corresponding prefix for a namespace uri in the current element scope.
    /// </summary>
    /// <param name="namespaceUri">The namespace uri.</param>
    /// <returns>The corresponding prefix. Returns null (Nothing in Visual Basic) if no prefix is found.</returns>
    public string? LookupPrefix(string namespaceUri)
    {
        if (string.IsNullOrEmpty(namespaceUri))
        {
            throw new ArgumentNullException(nameof(namespaceUri));
        }

        var node = this;

        while (node is not null)
        {
            var ret = node.LookupPrefixLocal(namespaceUri);
            if (!string.IsNullOrEmpty(ret))
            {
                return ret;
            }

            node = node.Parent;
        }

        return null;
    }

    #endregion

    /// <summary>
    /// Returns the next sibling element that is not an OpenXmlMiscNode element.
    /// </summary>
    /// <returns>The next sibling element that is not an OpenXmlMiscNode element.</returns>
    internal OpenXmlElement? GetNextNonMiscElementSibling()
    {
        var next = NextSibling();

        while (next is OpenXmlMiscNode)
        {
            next = next.NextSibling();
        }

        return next;
    }

    /// <summary>
    /// Returns the first child element that is not an OpenXmlMiscNode element.
    /// </summary>
    /// <returns>The first child element that is not an OpenXmlMiscNode element.</returns>
    internal OpenXmlElement? GetFirstNonMiscElementChild()
    {
        Debug.Assert(this is OpenXmlCompositeElement);

        var element = FirstChild;

        if (element is OpenXmlMiscNode)
        {
            return element.GetNextNonMiscElementSibling();
        }

        return element;
    }

    /// <summary>
    /// Gets the root element of the current OpenXmlElement element.
    /// </summary>
    /// <returns>
    /// Returns the root element if it is an OpenXmlPartRootElement element. Returns the current element if it is an OpenXmlPartRootElement element.
    /// Returns null (Nothing in Visual Basic) if the current element has no parent or the root element is not an OpenXmlPartRootElement element.
    /// </returns>
    internal OpenXmlPartRootElement? GetPartRootElement()
    {
        var root = this;

        while (root.Parent is not null)
        {
            root = root.Parent;
        }

        return root as OpenXmlPartRootElement;
    }

    /// <summary>
    /// Gets the part that the element is in.
    /// </summary>
    /// <returns>The part that the element is in, or null if it isn't in a part.</returns>
    internal OpenXmlPart? GetPart() => GetPartRootElement()?.OpenXmlPart;

    /// <summary>
    /// Gets the URI of the part that the element is in.
    /// </summary>
    /// <returns>The URI of the part that the element is in, or null if it isn't in a part.</returns>
    internal Uri? GetPartUri() => GetPart()?.Uri;

    /// <summary>
    /// Gets the position of the element among the children of its parent that have the same type.
    /// </summary>
    /// <returns>The position, starting at 1.</returns>
    internal int GetXPathIndex()
    {
        if (Parent is null)
        {
            return 1;
        }

        var count = 1;

        if (this is OpenXmlMiscNode)
        {
            return 1;
        }

        if (this is OpenXmlUnknownElement)
        {
            foreach (var child in Parent.ChildElements)
            {
                if (this == child)
                {
                    return count;
                }

                if (child is OpenXmlUnknownElement &&
                    child.NamespaceUri == NamespaceUri &&
                    child.LocalName == LocalName)
                {
                    count++;
                }
            }
        }
        else
        {
            var type = GetType();

            foreach (var child in Parent.ChildElements)
            {
                if (this == child)
                {
                    return count;
                }

                if (type == child.GetType())
                {
                    count++;
                }
            }
        }

        Debug.Assert(false);
        return count;
    }

    /// <summary>
    /// Gets the value of an attribute.
    /// </summary>
    /// <param name="localName">The local name of the attribute.</param>
    /// <param name="namespaceUri">The namespace URI of the attribute.</param>
    /// <returns>The value of the attribute, or null if the element doesn't have it.</returns>
    internal string? GetAttributeValueEx(string localName, string namespaceUri)
    {
        try
        {
            return GetAttribute(localName, namespaceUri).Value;
        }
        catch (KeyNotFoundException)
        {
            return null;
        }
    }

    internal bool CanContainChild(OpenXmlElement child)
    {
        if (this is OpenXmlCompositeElement)
        {
            var childType = child.Metadata.Type;

            foreach (var element in Metadata.Children.Elements)
            {
                if (element.Type == childType)
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// Tries to create a child element from the specified namespace URI and local name.
    /// </summary>
    /// <param name="fileFormat">The specified file format version.</param>
    /// <param name="namespaceUri">The namespace URI of the requested child element.</param>
    /// <param name="localName">The local name of the requested child element.</param>
    /// <returns>A new element, or null if this element can't contain a child with that name in the specified version.</returns>
    internal OpenXmlElement? TryCreateValidChild(FileFormatVersions fileFormat, string namespaceUri, string localName)
    {
        Debug.Assert(this is OpenXmlCompositeElement);

        var newElement = CreateElement(new(namespaceUri, localName), string.Empty);

        if (newElement is OpenXmlUnknownElement || !newElement.IsInVersion(fileFormat))
        {
            return null;
        }

        return newElement;
    }

    internal bool IsInVersion(FileFormatVersions version)
    {
        if (InitialVersion == FileFormatVersions.None)
        {
            return false;
        }

        return version.AtLeast(InitialVersion);
    }

    [DebuggerDisplay("Count = {GetCount()}")]
    [DebuggerTypeProxy(typeof(FeatureCollectionDebugView))]
    internal class ElementFeatureCollection(OpenXmlElement owner) : IFeatureCollection
    {
        AnnotationsFeature? annotationsFeature;

        public bool IsReadOnly => true;

        public int Revision => GetPartFeatures()?.Revision ?? 0;

        // What an element falls back to. GetInherited uses it too, for elements that have no feature collection.
        static IFeatureCollection Default => FeatureCollection.Default;

        public object? this[Type key]
        {
            get
            {
                if (key == typeof(AnnotationsFeature))
                {
                    return annotationsFeature ??= new();
                }

                if (key == typeof(IElementMetadata))
                {
                    return owner.Metadata;
                }

                return GetInherited(owner, key);
            }

            set => throw new NotImplementedException();
        }

        int GetCount() => this.Count();

        IFeatureCollection? GetPartFeatures() => owner.GetPart()?.Features;

        /// <summary>
        /// Gets a feature as the feature collection of an element does for everything but its own two features, without
        /// creating that collection.
        /// </summary>
        internal static TFeature GetInherited<TFeature>(OpenXmlElement owner)
            => GetInherited(owner, typeof(TFeature)) is TFeature feature
                ? feature
                : throw FeatureExtensions.NotRegistered<TFeature>();

        static object? GetInherited(OpenXmlElement owner, Type key)
            => owner.GetPart()?.Features[key] ?? Default[key];

        public void Set<TFeature>(TFeature? instance) => this[typeof(TFeature)] = instance;

        public TFeature? Get<TFeature>() => (TFeature?) this[typeof(TFeature)];

        public IEnumerator<KeyValuePair<Type, object>> GetEnumerator() => FeatureCollection.CreateEnumerator(this, [typeof(AnnotationsFeature), typeof(IElementMetadata)], default, GetPartFeatures(), Default);

        IEnumerator IEnumerable.GetEnumerator() => throw new NotImplementedException();
    }
}
