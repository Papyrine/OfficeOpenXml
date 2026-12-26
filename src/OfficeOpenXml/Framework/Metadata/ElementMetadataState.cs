// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

/// <summary>
/// The metadata of an element together with the values of its attributes. An element keeps the two in separate fields,
/// and only the values: which attributes they belong to is in the metadata.
/// </summary>
readonly struct ElementMetadataState(IElementMetadata metadata, OpenXmlSimpleType?[] attributeData)
{
    public ElementMetadataState(IElementMetadata metadata)
        : this(metadata, AttributeCollection.CreateData(metadata.Attributes))
    {
    }

    public AttributeCollection Attributes => new(Metadata.Attributes, attributeData);

    public IElementMetadata Metadata { get; } = metadata;
}
