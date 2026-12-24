// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaEnum
{
    string? summary;

    public QName Type { get; set; } = null!;

    public string Name { get; set; } = null!;

    public string Summary
    {
        get => summary ?? $"Defines the {Name} enumeration.";
        set => summary = value;
    }

    public IEnumerable<SchemaEnumFacet> Facets { get; set; } = [];

    public OfficeVersion Version { get; set; }
}
