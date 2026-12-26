// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class Part
{
    public required string Name { get; init; }

    public required string Base { get; init; }

    public bool IsPackage => string.Equals(Base, "OpenXmlPackage", StringComparison.Ordinal);

    public bool HasFixedContent => ContentType is not null;

    public string? ContentType { get; init; }

    public string? RelationshipType { get; init; }

    public string? Target { get; init; }

    public OfficeVersion Version { get; init; }

    public QName? Root { get; init; }

    public string? RootElement { get; init; }

    public string? Extension { get; init; }

    public required PartPaths Paths { get; init; }

    public IReadOnlyList<PartChild> Children { get; init; } = [];

    public IEnumerable<PartChild> GetPartConstraints() => Children.Where(c => !c.IsDataPartReference);

    public IEnumerable<PartChild> GetDataPartConstraints() => Children.Where(c => c.IsDataPartReference);
}
