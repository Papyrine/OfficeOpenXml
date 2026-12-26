// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaNamespace
{
    public required string TargetNamespace { get; init; }

    public IEnumerable<SchemaType> Types { get; set; } = [];

    public IEnumerable<SchemaEnum> Enums { get; set; } = [];
}
