// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents a base class for all root elements.
/// </summary>
public abstract class OpenXmlPartRootElement : OpenXmlCompositeElement
{
    bool? standaloneDeclaration;

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartRootElement class.
    /// </summary>
    protected OpenXmlPartRootElement()
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied OpenXmlPart.
    /// </summary>
    /// <param name="openXmlPart">The OpenXmlPart class.</param>
    protected OpenXmlPartRootElement(OpenXmlPart openXmlPart) => LoadFromPart(openXmlPart);

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied outer XML.
    /// </summary>
    /// <param name="outerXml">The outer XML of the element.</param>
    protected OpenXmlPartRootElement(string outerXml)
        : base(outerXml)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied list of child elements.
    /// </summary>
    /// <param name="childElements">All child elements.</param>
    protected OpenXmlPartRootElement(IEnumerable<OpenXmlElement> childElements)
        : base(childElements)
    {
    }

    /// <summary>
    /// Initializes a new instance of the OpenXmlPartRootElement class using the supplied array of child elements.
    /// </summary>
    /// <param name="childElements">All child elements</param>
    protected OpenXmlPartRootElement(params OpenXmlElement[] childElements)
        : base(childElements)
    {
    }

    /// <summary>
    /// Gets the OpenXmlElementContext.
    /// </summary>
    internal override OpenXmlElementContext RootElementContext => ExistingContext ??= new(Features.GetNamespaceResolver(), Features.GetRequired<ElementMetadataFactoryFeature>());

    /// <summary>
    /// Gets the context if something needed it already. Events are handled through it, so without one there is nothing
    /// to tell about a change.
    /// </summary>
    internal OpenXmlElementContext? ExistingContext { get; private set; }

    /// <summary>
    /// Gets or sets a value indicating whether the elements are still as they were loaded from <see cref="OpenXmlPart"/>,
    /// or last saved to it. It doesn't cover attribute values that were changed themselves, so use
    /// <see cref="IsChanged"/> to find out.
    /// </summary>
    internal bool IsAsLoaded { get; set; }

    // The number that the last save to the part started. Values changed since then have this one or a later one.
    int lastSave = SaveNumber.First;

    /// <summary>
    /// Gets whether saving this could write something else than what is in the part. When unsure, it is true.
    /// </summary>
    internal bool IsChanged() => !IsAsLoaded || HasEditedValues(lastSave);

    /// <summary>
    /// Load the DOM tree from the Open XML part.
    /// </summary>
    /// <param name="openXmlPart">The part this root element to be loaded from.</param>
    /// <exception cref="InvalidDataException">Thrown when the part contains an incorrect root element.</exception>
    internal void LoadFromPart(OpenXmlPart openXmlPart)
    {
        // Accessed before stream as it may cause the stream to reload
        var strictRelationshipFound = openXmlPart.OpenXmlPackage.StrictRelationshipFound;

        using var partStream = openXmlPart.GetStream(FileMode.Open, FileAccess.Read);
        LoadFromPart(openXmlPart, partStream, strictRelationshipFound);
    }

    /// <summary>
    /// Load the DOM tree from the Open XML part.
    /// </summary>
    /// <param name="openXmlPart">The part this root element to be loaded from.</param>
    /// <param name="partStream">The stream of the part.</param>
    /// <param name="strictRelationshipFound">Whether a strict relationship was found.</param>
    /// <returns>
    /// Returns true when the part stream is loaded successfully into this root element.
    /// Returns false when the part stream does not contain any xml element.
    /// </returns>
    /// <exception cref="InvalidDataException">Thrown when the part stream contains an incorrect root element.</exception>
    internal bool LoadFromPart(OpenXmlPart openXmlPart, Stream partStream, bool strictRelationshipFound)
    {
        IsAsLoaded = false;

        if (partStream.Length < 4)
        {
            // The XmlReader.Read() method requires at least four bytes from the data stream in order to begin parsing.
            return false;
        }

        var events = openXmlPart.Features.Get<IPartRootEventsFeature>();
        events?.OnChange(EventType.Reloading, openXmlPart);

        var context = RootElementContext;

        // set MaxCharactersInDocument to limit the part size on loading DOM.
        context.XmlReaderSettings.MaxCharactersInDocument = openXmlPart.MaxCharactersInPart;

        context.XmlReaderSettings.DtdProcessing = DtdProcessing.Prohibit; // set to prohibit explicitly for security fix

        using (var xmlReader = XmlConvertingReaderFactory.Create(partStream, Features.GetNamespaceResolver(), context.XmlReaderSettings, strictRelationshipFound, openXmlPart.MaxDepthInPart))
        {
            context.MCSettings = openXmlPart.MCSettings;

            xmlReader.Read();

            if (xmlReader.NodeType == XmlNodeType.XmlDeclaration)
            {
                var standaloneAttribute = xmlReader.GetAttribute("standalone");
                if (standaloneAttribute is not null)
                {
                    standaloneDeclaration = standaloneAttribute.Equals("yes", StringComparison.OrdinalIgnoreCase);
                }
            }

            if (!xmlReader.EOF)
            {
                xmlReader.MoveToContent();
            }

            if (xmlReader.EOF
                || xmlReader.NodeType != XmlNodeType.Element
                || !xmlReader.IsStartElement())
            {
                // the stream does NOT contains any xml element.
                return false;
            }

            var resolver = Features.GetNamespaceResolver();
            var qname = new OpenXmlQualifiedName(xmlReader.NamespaceURI, xmlReader.LocalName);

            if (!resolver.IsKnown(qname.Namespace) || !QName.Equals(qname))
            {
                var elementQName = new XmlQualifiedName(xmlReader.LocalName, xmlReader.NamespaceURI).ToString();
                var msg = SR.Format(ExceptionMessages.Fmt_PartRootIsInvalid, elementQName, XmlQualifiedName.ToString());

                throw new InvalidDataException(msg);
            }

            // remove all children and clear all attributes
            OuterXml = string.Empty;
            var mcContextPushed = PushMcContext(xmlReader, context);
            Load(xmlReader, context.LoadMode, context);
            if (mcContextPushed)
            {
                PopMcContext(context);
            }
        }

        // A root can be loaded from another part than its own. Processing markup compatibility and translating strict
        // documents change the elements while they are loaded.
        IsAsLoaded =
            ReferenceEquals(openXmlPart, OpenXmlPart) &&
            context.MCSettings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess &&
            !strictRelationshipFound;

        events?.OnChange(EventType.Reloaded, openXmlPart);

        return true;
    }

    /// <summary>
    /// Save the DOM into the OpenXML part.
    /// </summary>
    internal void SaveToPart(OpenXmlPart openXmlPart)
    {
        var isOwnPart = ReferenceEquals(this, openXmlPart.PartRootElement);

        // If we're saving the existing root to the the part, we don't need to unload the root as they're already equal
        using (var partStream = openXmlPart.GetStream(FileMode.Create, unloadRootOnChange: !isOwnPart))
        {
            Save(partStream);
        }

        // The part has what the elements have now, so it doesn't have to be written again until something changes.
        // Closing the package after saving would otherwise do that for every part that was created or changed.
        // Text that wasn't parsed was written as it is, and parsing it can change it.
        if (isOwnPart &&
            XmlParsed &&
            SaveNumber.TryStartNext(out var number))
        {
            lastSave = number;
            IsAsLoaded = true;
        }
    }

    /// <summary>
    /// Saves the DOM tree to the specified stream.
    /// </summary>
    /// <param name="stream">
    /// The stream to which to save the XML.
    /// </param>
    public void Save(Stream stream)
    {
        var settings = new XmlWriterSettings
        {
            CloseOutput = true,

            // We use UTF8 with no BOM as some viewers that consume documents cannot handle the BOM
            Encoding = new UTF8Encoding(false),
        };

        var events = Features.Get<IPartRootEventsFeature>();
        events?.OnChange(EventType.Saving, OpenXmlPart);

        using (var xmlWriter = new XmlDOMTextWriter(stream, settings))
        {
            if (standaloneDeclaration is not null)
            {
                xmlWriter.WriteStartDocument(standaloneDeclaration.Value);
            }

            WriteTo(xmlWriter);

            // Do not call WriteEndDocument if this root element is not parsed.
            // In that case, the WriteTo() will just call WriteRaw() with the raw xml,
            // so no WriteStartElement() needs to be called. Since the XmlWriter will
            // still on document start state. Call WriteEndDocument() will cause exception.
            if (XmlParsed)
            {
                xmlWriter.WriteEndDocument();
            }
        }

        events?.OnChange(EventType.Saved, OpenXmlPart);
    }

    /// <summary>
    /// Gets the part that is associated with the DOM tree.
    /// It returns null when the DOM tree is not associated with a part.
    /// </summary>
    public OpenXmlPart? OpenXmlPart { get; internal set; }

    /// <summary>
    /// Saves the data in the DOM tree back to the part. This method can
    /// be called multiple times and each time it is called, the stream
    /// will be flushed.
    /// </summary>
    /// <remarks>
    /// Call this method explicitly to save the changes in the DOM tree.
    /// </remarks>
    /// <exception cref="InvalidOperationException">Thrown when the tree is not associated with a part.</exception>
    public void Save()
    {
        if (OpenXmlPart is null)
        {
            throw new InvalidOperationException(ExceptionMessages.CannotSaveDomTreeWithoutAssociatedPart);
        }

        SaveToPart(OpenXmlPart);
    }

    /// <summary>
    /// Reloads the part content into an Open XML DOM tree. This method can
    /// be called multiple times and each time it is called, the tree will
    /// be reloaded and previous changes on the tree are abandoned.
    /// </summary>
    /// <exception cref="InvalidOperationException">Thrown when the tree is not associated with a part.</exception>
    public void Reload()
    {
        if (OpenXmlPart is null)
        {
            throw new InvalidOperationException(ExceptionMessages.CannotReloadDomTreeWithoutAssociatedPart);
        }

        LoadFromPart(OpenXmlPart);
    }

    /// <summary>
    /// Saves the current node to the specified XmlWriter.
    /// </summary>
    /// <param name="xmlWriter">
    /// The XmlWriter to which to save the current node.
    /// </param>
    public override void WriteTo(XmlWriter xmlWriter)
    {
        if (XmlParsed)
        {
            // check the namespace mapping defined in this node first. because till now xmlWriter don't know the mapping defined in the current node.
            var prefix = LookupPrefixLocal(NamespaceUri);

            // if not defined in the current node, try the xmlWriter
            if (Parent is not null && prefix.IsNullOrEmpty())
            {
                prefix = xmlWriter.LookupPrefix(NamespaceUri);
            }

            // if xmlWriter didn't find it, it means the node is constructed by user and is not in the tree yet
            // in this case, we use the predefined prefix
            if (prefix.IsNullOrEmpty())
            {
                prefix = Features.GetNamespaceResolver().LookupPrefix(QName.Namespace.Uri);
            }

            xmlWriter.WriteStartElement(prefix, LocalName, NamespaceUri);

            // fix bug #225919, write out all namespace into to root
            foreach (var item in GetNamespacesToAdd())
            {
                xmlWriter.WriteAttributeString(OpenXmlElementContext.XmlnsPrefix, item.Key, OpenXmlElementContext.XmlnsUri, item.Value);
            }

            WriteAttributesTo(xmlWriter);

            if (HasChildren || !string.IsNullOrEmpty(InnerText))
            {
                WriteContentTo(xmlWriter);
                xmlWriter.WriteFullEndElement();
            }
            else
            {
                xmlWriter.WriteEndElement();
            }
        }
        else
        {
            xmlWriter.WriteRaw(RawOuterXml);
        }
    }

    /// <summary>
    /// The declarations of the elements in this one that are also written on this one, when it doesn't have them.
    /// </summary>
    internal IEnumerable<KeyValuePair<string, string>> GetNamespacesToAdd()
    {
        // Without any declarations here none are added, so there is no need to look for others
        if (WriteAllNamespaceOnRoot && NamespaceDeclField is not null)
        {
            var namespaces = new Dictionary<string, string>();

            foreach (var element in Descendants())
            {
                if (element.NamespaceDeclField is not null)
                {
                    foreach (var item in element.NamespaceDeclField)
                    {
                        if (!namespaces.ContainsKey(item.Key))
                        {
                            namespaces.Add(item.Key, item.Value);
                        }
                    }
                }
            }

            foreach (var namespacePair in namespaces)
            {
                if (!namespacePair.Key.IsNullOrEmpty())
                {
                    if (string.IsNullOrEmpty(LookupPrefixLocal(namespacePair.Value)) &&
                        string.IsNullOrEmpty(LookupNamespaceLocal(namespacePair.Key)))
                    {
                        yield return namespacePair;
                    }
                }
            }
        }
    }

    /// <summary>
    /// Gets a value indicating whether the Save method will try write all namespace declaration on the root element.
    /// </summary>
    internal virtual bool WriteAllNamespaceOnRoot => true;
}
