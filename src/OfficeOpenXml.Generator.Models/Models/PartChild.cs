// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class PartChild
{
    public bool MinOccursIsNonZero { get; init; }

    public bool MaxOccursGreatThanOne { get; init; }

    public bool IsDataPartReference { get; init; }

    public required string ApiName { get; init; }

    public required string Name { get; init; }

    public bool HasFixedContent { get; init; }

    public bool IsSpecialEmbeddedPart { get; init; }
}
