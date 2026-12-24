// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaElement
{
    string? propertyComments;

    public TypedQName Name { get; set; } = null!;

    public string PropertyName { get; set; } = null!;

    public string PropertyComments
    {
        get => propertyComments ?? PropertyName;
        set => propertyComments = value;
    }
}
