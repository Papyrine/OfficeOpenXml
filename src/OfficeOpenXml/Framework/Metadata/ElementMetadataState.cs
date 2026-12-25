// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

readonly struct ElementMetadataState(IElementMetadata metadata)
{
    public bool IsEmpty => Attributes.IsEmpty;

    public AttributeCollection Attributes { get; } = new(metadata.Attributes);

    public IElementMetadata Metadata { get; } = metadata;
}
