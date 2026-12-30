// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

/// <summary>
/// Feature to allow access to <see cref="XElement"/> representation of a <see cref="OpenXmlPart"/>.
/// </summary>
sealed class OpenXmlPartRootXElementFeature : IDisposable
{
    readonly OpenXmlPart part;
    readonly IPartRootEventsFeature events;

    XDocument? partXDocument;

    OpenXmlPartRootXElementFeature(OpenXmlPart part)
    {
        this.part = part;
        events = this.part.Features.GetRequired<IPartRootEventsFeature>();

        events.Change += OnPartRootChange;
    }

    public static OpenXmlPartRootXElementFeature GetOrAdd(OpenXmlPart part)
    {
        if (part.Features.Get<OpenXmlPartRootXElementFeature>() is { } existing)
        {
            return existing;
        }

        part.AddPartRootEventsFeature();

        var feature = new OpenXmlPartRootXElementFeature(part);

        part.Features.Set(feature);
        part.Features.GetRequired<IDisposableFeature>().Register(feature);

        return feature;
    }

    /// <summary>
    /// Gets or sets the associated <see cref="XDocument" />. Setting will save the underlying <see cref="OpenXmlPart"/>.
    /// </summary>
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
                { Document: { } document } => document,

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

    /// <summary>
    /// Gets or sets the associated <see cref="XElement"/>. Setting will save the underlying <see cref="OpenXmlPart"/>.
    /// </summary>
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

    /// <summary>
    /// Gets a value indicating whether the <see cref="Root"/> is loaded from the part or it has been set.
    /// </summary>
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

    /// <summary>
    /// Saves the currently loaded, non-null <see cref="Root"/>, if any, to the <see cref="OpenXmlPart"/>.
    /// </summary>
    /// <returns>
    /// <see langword="true"/>, if the currently loaded, non-null <see cref="Root"/> was saved;
    /// <see langword="false"/>, otherwise.
    /// </returns>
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
