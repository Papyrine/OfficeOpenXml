// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

internal readonly struct ElementMetadataState
{
    public bool IsEmpty => Attributes.IsEmpty;

    public ElementMetadataState(IElementMetadata metadata)
    {
        Attributes = new AttributeCollection(metadata.Attributes);
        Metadata = metadata;
    }

    public AttributeCollection Attributes { get; }

    public IElementMetadata Metadata { get; }
}
