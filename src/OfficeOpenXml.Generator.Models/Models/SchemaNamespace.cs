// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaNamespace
{
    public required string TargetNamespace { get; init; }

    public IReadOnlyList<SchemaType> Types { get; init; } = [];

    public IReadOnlyList<SchemaEnum> Enums { get; init; } = [];
}
