// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaEnum
{
    public required QName Type { get; init; }

    public required string Name { get; init; }

    public string Summary
    {
        get => field ?? $"Defines the {Name} enumeration.";
        init;
    }

    public required IReadOnlyList<SchemaEnumFacet> Facets { get; init; }

    public OfficeVersion Version { get; init; }
}
