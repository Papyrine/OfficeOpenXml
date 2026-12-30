// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Defines the XmlConvertingReader - This XmlReader tries to replace the Strict namespaces with equivalent Transitional namespaces.
/// </summary>
class XmlConvertingReader : XmlReader,
    IXmlLineInfo
{
    /// <summary>
    /// Creates an instance of <see cref="XmlConvertingReader"/>
    /// </summary>
    /// <param name="baseReader">The reader to read from.</param>
    /// <param name="resolver">What knows the namespaces.</param>
    /// <param name="strictRelationshipFound">Whether strict translation is enabled.</param>
    /// <param name="maxDepth">How deep elements can be nested, where the root element is 1. There is no limit when it is 0.</param>
    public XmlConvertingReader(XmlReader baseReader, IOpenXmlNamespaceResolver resolver, bool strictRelationshipFound, int maxDepth = 0)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(maxDepth);
        this.maxDepth = maxDepth;
        this.resolver = resolver;
        BaseReader = baseReader;
        StrictRelationshipFound = strictRelationshipFound;
    }

    readonly IOpenXmlNamespaceResolver resolver;
    readonly int maxDepth;

    /// <summary>
    /// Gets the namespace resolver that the reader was created with. The elements it reads use it, and don't have to
    /// walk up to the root to find theirs.
    /// </summary>
    public IOpenXmlNamespaceResolver NamespaceResolver => resolver;

    /// <summary>
    /// Gets the inner <see cref="XmlReader"/>
    /// </summary>
    protected XmlReader BaseReader { get; }

    /// <summary>
    /// Gets a value indicating whether strict translation is enabled.
    /// </summary>
    public bool StrictRelationshipFound { get; }

    /// <summary>
    /// Gets a value indicating whether the attribute the reader is on has the name and value that ISO Strict gives it, so
    /// that they have to be translated too. Text can be read before anything is known about its document, and then it
    /// is strict when its namespaces are.
    /// </summary>
    public bool IsStrictAttribute
    {
        get
        {
            if (!StrictRelationshipFound)
            {
                return false;
            }

            // An attribute without a namespace doesn't tell
            var uri = BaseReader.NamespaceURI;
            return uri.Length == 0 || !string.Equals(uri, TranslateNamespace(uri), StringComparison.Ordinal);
        }
    }

    /// <inheritdoc/>
    public override void Close() => BaseReader.Close();

    /// <inheritdoc/>
    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);

        BaseReader.Dispose();
    }

    /// <inheritdoc/>
    public override bool Read()
    {
        if (!BaseReader.Read())
        {
            return false;
        }

        // Here, because everything that moves to another element does it with this method, also what skips elements
        if (maxDepth != 0 &&
            BaseReader.Depth >= maxDepth &&
            BaseReader.NodeType == XmlNodeType.Element)
        {
            throw new InvalidDataException(SR.Format(ExceptionMessages.Fmt_ElementsNestedTooDeep, maxDepth));
        }

        return true;
    }

    /// <inheritdoc/>
    public override string GetAttribute(int index) => BaseReader.GetAttribute(index);

    /// <inheritdoc/>
    public override string? GetAttribute(string name) => BaseReader.GetAttribute(name);

    /// <inheritdoc/>
    public override string? GetAttribute(string localName, string? namespaceURI) => BaseReader.GetAttribute(localName, namespaceURI);

    /// <inheritdoc/>
    public override string? LookupNamespace(string prefix) => BaseReader.LookupNamespace(prefix);

    /// <inheritdoc/>
    public override void MoveToAttribute(int index) => BaseReader.MoveToAttribute(index);

    /// <inheritdoc/>
    public override bool MoveToAttribute(string name) => BaseReader.MoveToAttribute(name);

    /// <inheritdoc/>
    public override bool MoveToAttribute(string localName, string? namespaceURI) => BaseReader.MoveToAttribute(localName, namespaceURI);

    /// <inheritdoc/>
    public override bool MoveToElement() => BaseReader.MoveToElement();

    /// <inheritdoc/>
    public override bool MoveToFirstAttribute() => BaseReader.MoveToFirstAttribute();

    /// <inheritdoc/>
    public override bool MoveToNextAttribute() => BaseReader.MoveToNextAttribute();

    /// <inheritdoc/>
    public override bool ReadAttributeValue() => BaseReader.ReadAttributeValue();

    /// <inheritdoc/>
    public override void ResolveEntity() => BaseReader.ResolveEntity();

    /// <inheritdoc/>
    public override int ReadValueChunk(char[] buffer, int index, int count) => BaseReader.ReadValueChunk(buffer, index, count);

    /// <inheritdoc/>
    public override int AttributeCount => BaseReader.AttributeCount;

#pragma warning disable CS8603
    /// <inheritdoc/>
    public override string BaseURI => BaseReader.BaseURI;
#pragma warning restore CS8603

    /// <inheritdoc/>
    public override bool CanReadBinaryContent => BaseReader.CanReadBinaryContent;

    /// <inheritdoc/>
    public override bool CanReadValueChunk => BaseReader.CanReadValueChunk;

    /// <inheritdoc/>
    public override bool CanResolveEntity => BaseReader.CanResolveEntity;

    /// <inheritdoc/>
    public override int Depth => BaseReader.Depth;

    /// <inheritdoc/>
    public override bool EOF => BaseReader.EOF;

    /// <inheritdoc/>
    public override bool HasValue => BaseReader.HasValue;

    /// <inheritdoc/>
    public override bool IsDefault => BaseReader.IsDefault;

    /// <inheritdoc/>
    public override bool IsEmptyElement => BaseReader.IsEmptyElement;

    /// <inheritdoc/>
    public override string this[int index] => BaseReader[index];

    /// <inheritdoc/>
    public override string? this[string name] => BaseReader[name];

    /// <inheritdoc/>
    public override string? this[string name, string? namespaceURI] => BaseReader[name, namespaceURI];

    /// <inheritdoc/>
    public override string LocalName => BaseReader.LocalName;

    /// <inheritdoc/>
    public override string Name => BaseReader.Name;

    /// <inheritdoc/>
    public override string NamespaceURI => TranslateNamespace(BaseReader.NamespaceURI);

    /// <inheritdoc/>
    public override XmlNameTable NameTable => BaseReader.NameTable;

    /// <inheritdoc/>
    public override XmlNodeType NodeType => BaseReader.NodeType;

    /// <inheritdoc/>
    public override string Prefix => BaseReader.Prefix;

    /// <inheritdoc/>
    public override char QuoteChar => BaseReader.QuoteChar;

    /// <inheritdoc/>
    public override ReadState ReadState => BaseReader.ReadState;

    /// <inheritdoc/>
    public override string Value => BaseReader.NodeType == XmlNodeType.Attribute ? ApplyStrictTranslation(BaseReader.Value) : BaseReader.Value;

    /// <inheritdoc/>
    public override string XmlLang => BaseReader.XmlLang;

    /// <inheritdoc/>
    public override XmlSpace XmlSpace => BaseReader.XmlSpace;

    int IXmlLineInfo.LineNumber => XmlLineInfo.Get(BaseReader).LineNumber;

    int IXmlLineInfo.LinePosition => XmlLineInfo.Get(BaseReader).LinePosition;

    bool IXmlLineInfo.HasLineInfo() => XmlLineInfo.Get(BaseReader).HasLineInfo();

    // Nearly every node has the same namespace as the one before, and the reader gives the same string for it. So the
    // last one is kept with what it was translated to, which saves looking it up for every node. The one before it is
    // kept too, because two often take turns, such as that of the elements and that of xml:space.
    string? lastNamespace;
    string lastTranslatedNamespace = string.Empty;
    string? previousNamespace;
    string previousTranslatedNamespace = string.Empty;

    string TranslateNamespace(string uri)
    {
        if (uri.Length == 0)
        {
            return uri;
        }

        if (ReferenceEquals(uri, lastNamespace))
        {
            return lastTranslatedNamespace;
        }

        (lastNamespace, previousNamespace) = (previousNamespace, lastNamespace);
        (lastTranslatedNamespace, previousTranslatedNamespace) = (previousTranslatedNamespace, lastTranslatedNamespace);

        if (!ReferenceEquals(uri, lastNamespace))
        {
            lastTranslatedNamespace = ApplyStrictTranslation(uri);
            lastNamespace = uri;
        }

        return lastTranslatedNamespace;
    }

    string ApplyStrictTranslation(string text)
    {
        // Also called for the value of every attribute, and nearly none of them is a namespace. All the namespaces
        // that are translated start with this.
        if (!text.StartsWith("http://", StringComparison.Ordinal))
        {
            return text;
        }

        if (StrictRelationshipFound)
        {
            if (resolver.TryGetTransitionalNamespace(text, out var transitionalNamespace))
            {
                return transitionalNamespace.Uri;
            }
        }
        else if (resolver.TryGetExtendedNamespace(text, out var extendedNamespace))
        {
            return extendedNamespace.Uri;
        }

        return text;
    }
}
