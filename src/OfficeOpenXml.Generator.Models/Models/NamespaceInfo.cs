// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class NamespaceInfo
{
    public required string Prefix { get; init; }

    public required string Uri { get; init; }

    public OfficeVersion Version { get; init; }
}
