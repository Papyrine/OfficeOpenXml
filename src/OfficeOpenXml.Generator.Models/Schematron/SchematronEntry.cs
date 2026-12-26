// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator.Schematron;

public class SchematronEntry
{
    public required QName Context { get; init; }

    public string Test { get; set; } = string.Empty;

    public OfficeVersion Version { get; set; }

    public OfficeApplication App { get; set; }
}
