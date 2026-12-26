// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class Argument
{
    public ArgumentType Type { get; init; }

    public string? Name { get; init; }

    public required string Value { get; init; }
}
