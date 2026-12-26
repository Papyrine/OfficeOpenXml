// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class StronglyTypedElement
{
    public required TypedQName Name { get; init; }

    public required string ClassName { get; init; }

    public string? PartClassName { get; init; }
}
