// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using System.Xml;
using System.Xml.Linq;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

sealed class OpenXmlPartRootXElementFeature : IOpenXmlPartRootXElementFeature, IDisposable
{
    readonly OpenXmlPart part;
    readonly IPartRootEventsFeature events;

    XDocument? partXDocument;

    public OpenXmlPartRootXElementFeature(OpenXmlPart part)
    {
        this.part = part;
        events = this.part.Features.GetRequired<IPartRootEventsFeature>();

        events.Change += OnPartRootChange;
    }

    /// <inheritdoc />
    public XDocument Document
    {
        get
        {
            if (partXDocument is not null)
            {
                if (partXDocument.Root is null)
                {
                    // Add null or the root XElement.
                    partXDocument.Add(LoadRootXElement());
                }

                return partXDocument;
            }

            partXDocument = LoadRootXElement() switch
            {
                // The part is empty.
                null => new(new XDeclaration("1.0", "UTF-8", "yes")),

                // The part has XML content that was loaded from the part stream.
                { Document: { } } root => root.Document!,

                // The part has XML content that was loaded from RootElement.OuterXml.
                var root => new(new("1.0", "UTF-8", "yes"), root),
            };

            return partXDocument;
        }

        set
        {
            if (value.Root is null)
            {
                throw new ArgumentException("Root must not be null.");
            }

            partXDocument = value;

            Save();
        }
    }

    /// <inheritdoc />
    [DisallowNull]
    public XElement? Root
    {
        get => Document.Root;

        set
        {
            ArgumentNullException.ThrowIfNull(value);

            if (partXDocument is null)
            {
                partXDocument = new(new("1.0", "UTF-8", "yes"), value);
            }
            else if (partXDocument.Root is null)
            {
                partXDocument.Add(value);
            }
            else
            {
                partXDocument.Root.ReplaceWith(value);
            }

            Save();
        }
    }

    /// <inheritdoc />
    [MemberNotNullWhen(true, nameof(partXDocument))]
    [MemberNotNullWhen(true, nameof(Root))]
    public bool IsRootXElementLoaded => partXDocument?.Root is not null;

    XElement? LoadRootXElement() =>
        // The XElement.Parse() method will return a non-null XElement that is not associated
        // to an XDocument, i.e., the Document property is null. LoadRootXElementFromStream()
        // returns null or an XElement that is associated to an XDocument.
        part.IsRootElementLoaded
            ? XElement.Parse(part.RootElement.OuterXml)
            : LoadRootXElementFromStream();

    XElement? LoadRootXElementFromStream()
    {
        using var stream = part.GetStream(FileMode.OpenOrCreate, FileAccess.Read);

        if (stream.Length == 0)
        {
            return null;
        }

        using var xmlReader = XmlReader.Create(stream);
        var partXDocument = XDocument.Load(xmlReader);

        return partXDocument.Root;
    }

    /// <inheritdoc />
    public bool Save()
    {
        if (!IsRootXElementLoaded)
        {
            return false;
        }

        using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
        using (var xmlWriter = new XmlDOMTextWriter(stream))
        {
            partXDocument.Save(xmlWriter);
        }

        if (part.IsRootElementLoaded)
        {
            part.RootElement.Reload();
        }

        return true;
    }

    void OnPartRootChange(FeatureEventArgs<OpenXmlPart> obj)
    {
        if (part == obj.Argument && partXDocument?.Root is not null)
        {
            partXDocument.Root.Remove();
        }
    }

    /// <inheritdoc />
    public void Dispose() => events.Change -= OnPartRootChange;
}
