// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class PartChild
{
    public bool MinOccursIsNonZero { get; set; }

    public bool MaxOccursGreatThanOne { get; set; }

    public bool IsDataPartReference { get; set; }

    public required string ApiName { get; init; }

    public required string Name { get; init; }

    public bool HasFixedContent { get; set; }

    public bool IsSpecialEmbeddedPart { get; set; }
}
