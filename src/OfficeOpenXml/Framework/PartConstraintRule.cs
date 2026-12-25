// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

readonly struct PartConstraintRule(
    string relationship,
    string? contentType,
    bool minOccursIsNonZero,
    bool maxOccursGreatThanOne,
    FileFormatVersions version)
{
    /// <summary>
    /// Gets the relationship type.
    /// </summary>
    public string RelationshipType { get; } = relationship;

    /// <summary>
    /// Gets the content type of the part. Some types with fixed content types have
    /// same relationship type but different content type.
    /// </summary>
    /// <remarks>This value is null for non-fixed content type.</remarks>
    public string? ContentType { get; } = contentType;

    /// <summary>
    /// Gets a value indicating whether the min occurs > 0, (i.e. is required).
    /// </summary>
    public bool MinOccursIsNonZero { get; } = minOccursIsNonZero;

    /// <summary>
    /// Gets a value indicating whether max occurs > 1, (i.e. has multiple occurrences).
    /// </summary>
    public bool MaxOccursGreatThanOne { get; } = maxOccursGreatThanOne;

    /// <summary>
    /// Gets the file format version information.
    /// </summary>
    public FileFormatVersions FileFormat { get; } = version;
}
