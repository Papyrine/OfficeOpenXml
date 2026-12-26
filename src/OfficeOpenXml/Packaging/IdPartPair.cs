// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Represents a (RelationshipId, OpenXmlPart) pair.
/// </summary>
/// <param name="id">The relationship ID.</param>
/// <param name="part">The OpenXmlPart.</param>
public readonly struct IdPartPair(string id, OpenXmlPart part) : IEquatable<IdPartPair>
{
    /// <summary>
    /// Gets the relationship ID in the pair.
    /// </summary>
    public string RelationshipId { get; } = id;

    /// <summary>
    /// Gets the OpenXmlPart in the pair.
    /// </summary>
    public OpenXmlPart OpenXmlPart { get; } = part;

    /// <inheritdoc/>
    public override bool Equals(object? obj) => obj is IdPartPair other && Equals(other);

    /// <inheritdoc/>
    public override int GetHashCode() => HashCode.Combine(RelationshipId);

    /// <inheritdoc/>
    public bool Equals(IdPartPair other)
        => string.Equals(RelationshipId, other.RelationshipId, StringComparison.Ordinal) && Equals(OpenXmlPart, other.OpenXmlPart);

#pragma warning disable CS1591 // Missing XML comment for publicly visible type or member
    public static bool operator ==(IdPartPair left, IdPartPair right) => left.Equals(right);

    public static bool operator !=(IdPartPair left, IdPartPair right) => !(left == right);
#pragma warning restore CS1591 // Missing XML comment for publicly visible type or member
}
