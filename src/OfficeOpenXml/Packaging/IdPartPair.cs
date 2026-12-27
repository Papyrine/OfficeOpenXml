// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Represents a (RelationshipId, OpenXmlPart) pair.
/// </summary>
public readonly record struct IdPartPair
{
    /// <summary>
    /// Initializes a new instance of the <see cref="IdPartPair"/> struct.
    /// </summary>
    /// <param name="id">The relationship ID.</param>
    /// <param name="part">The OpenXmlPart.</param>
    public IdPartPair(string id, OpenXmlPart part)
    {
        RelationshipId = id;
        OpenXmlPart = part;
    }

    /// <summary>
    /// Gets the relationship ID in the pair.
    /// </summary>
    public string RelationshipId { get; }

    /// <summary>
    /// Gets the OpenXmlPart in the pair.
    /// </summary>
    public OpenXmlPart OpenXmlPart { get; }
}
