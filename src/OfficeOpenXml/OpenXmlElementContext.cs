// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents the OpenXml loading context.
/// </summary>
public class OpenXmlElementContext
{
    internal const string XmlnsUri = "http://www.w3.org/2000/xmlns/";
    internal const string XmlnsPrefix = "xmlns";

    [AllowNull]
    internal MarkupCompatibilityProcessSettings MCSettings
    {
        get => field ??= new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2007.AndLater());
        set;
    }

    /// <summary>
    /// Gets the XmlReaderSettings to be used by internal XmlReader
    /// </summary>
    internal XmlReaderSettings XmlReaderSettings { get; }

    /// <summary>
    /// Gets load mode
    /// </summary>
    internal OpenXmlLoadMode LoadMode { get; } = OpenXmlLoadMode.Full;

    /// <summary>
    /// Gets layers to be full populated, only effective when LoadMode==Lazy.
    /// Start from 0 (populate only the children layer). The magic number of 3
    /// is currently used, but could potentially be made into a public property
    /// so a user can control this
    /// </summary>
    internal static int LazySteps => 3;

    internal MCContext MCContext { get; }

    internal uint ACBlockLevel { get; set; }

    internal OpenXmlElementContext(IOpenXmlNamespaceResolver resolver, IElementMetadataFactoryFeature metadataFactory)
    {
        MCContext = new(resolver);
        MetadataFactory = metadataFactory;
        XmlReaderSettings = CreateDefaultXmlReaderSettings();
    }

    /// <summary>
    /// Gets what creates the metadata of elements. It is found once for the part that is loaded, so that each element
    /// doesn't have to walk up to the root for it.
    /// </summary>
    internal IElementMetadataFactoryFeature MetadataFactory { get; }

    internal static XmlReaderSettings CreateDefaultXmlReaderSettings() => new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        NameTable = new NameTable(),

        // Set IgnoreWhitespace to false for the SDK to handle the whitespace node type. We have to do this because
        // PPT does not use the preserve attribute (xml:space="preserve") for non-ignorable whitespace.
        IgnoreWhitespace = false,
    };

    /// <summary>
    /// Determines whether the namespace uri equals @"http://www.w3.org/2000/xmlns/".
    /// </summary>
    /// <param name="nsUri">The namespace uri.</param>
    /// <returns>Returns true if nsUri equals @"http://www.w3.org/2000/xmlns/".</returns>
    internal bool IsXmlnsUri(string nsUri) => string.Equals(XmlReaderSettings.NameTable?.Get(nsUri), XmlnsUri, StringComparison.Ordinal);

    /// <summary>
    /// Fires the ElementInserting event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to insert.</param>
    /// <param name="parent">The parent element.</param>
    internal bool ElementInsertingEvent(OpenXmlElement element, OpenXmlElement parent) => Raise(ElementInserting, element, parent);

    /// <summary>
    /// Fires the ElementInserted event.
    /// </summary>
    /// <param name="element">The inserted OpenXmlElement element.</param>
    /// <param name="parent">The parent element.</param>
    internal void ElementInsertedEvent(OpenXmlElement element, OpenXmlElement parent) => Raise(ElementInserted, element, parent);

    /// <summary>
    /// Fires the ElementRemoving event.
    /// </summary>
    /// <param name="element">The OpenXmlElement element to remove.</param>
    /// <param name="parent">The parent element.</param>
    internal bool ElementRemovingEvent(OpenXmlElement element, OpenXmlElement parent) => Raise(ElementRemoving, element, parent);

    /// <summary>
    /// Fires the ElementRemoved event.
    /// </summary>
    /// <param name="element">The removed OpenXmlElement element.</param>
    /// <param name="parent">The parent element.</param>
    internal void ElementRemovedEvent(OpenXmlElement element, OpenXmlElement parent) => Raise(ElementRemoved, element, parent);

    // Returns whether something handles the event
    bool Raise(EventHandler<ElementEventArgs>? handler, OpenXmlElement element, OpenXmlElement parent)
    {
        if (handler is null)
        {
            return false;
        }

        handler(this, new(element, parent));
        return true;
    }

    /// <summary>
    /// Occurs when an element is about to be inserted into the element hierarchy.
    /// </summary>
    public event EventHandler<ElementEventArgs>? ElementInserting;

    /// <summary>
    /// Occurs when an element has been inserted into the element hierarchy.
    /// </summary>
    public event EventHandler<ElementEventArgs>? ElementInserted;

    /// <summary>
    /// Occurs when an element is being removed from the element hierarchy.
    /// </summary>
    public event EventHandler<ElementEventArgs>? ElementRemoving;

    /// <summary>
    /// Occurs when an element has been removed from the element hierarchy.
    /// </summary>
    public event EventHandler<ElementEventArgs>? ElementRemoved;
}
