// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaElement
{
    public required TypedQName Name { get; init; }

    public string? PropertyName { get; init; }

    public string? PropertyComments
    {
        get => field ?? PropertyName;
        init;
    }
}
