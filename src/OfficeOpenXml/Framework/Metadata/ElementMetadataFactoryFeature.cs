// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

class ElementMetadataFactoryFeature : IElementMetadataFactoryFeature
{
    readonly ConcurrentDictionary<Type, ElementMetadata> lookup = new(
    [
        new(typeof(OpenXmlUnknownElement), new()),
        new(typeof(OpenXmlMiscNode), new()),
    ]);

    public IElementMetadata GetMetadata(OpenXmlElement element)
    {
        var type = element.GetType();

        // Use TryGetValue first for the common case of already existing types to limit number of allocations
        if (lookup.TryGetValue(type, out var result))
        {
            return result;
        }

        var metadata = CreateMetadata(element);

        // Another thread may have added it first. Validation compares constraint instances, so every element must use the same one.
        return lookup.GetOrAdd(type, metadata);
    }

    static ElementMetadata CreateMetadata(OpenXmlElement element)
    {
        var builder = new ElementMetadata.Builder(OpenXmlElement.ElementFeatureCollection.GetInherited<IOpenXmlNamespaceResolver>(element));

        element.ConfigureMetadata(builder);

        return builder.Build();
    }
}
