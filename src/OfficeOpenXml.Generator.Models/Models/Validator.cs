// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class Validator
{
    public IReadOnlyList<Argument> Arguments { get; init; } = [];

    public QName? Type { get; init; }

    public bool IsList { get; init; }

    public required string Name { get; init; }

    public OfficeVersion? Version { get; init; }

    public int? UnionId { get; init; }

    public bool IsInitialVersion { get; init; }
}
