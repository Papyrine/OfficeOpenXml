// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator;

public record PackageInformation(string ClassName, IEnumerable<Part> Parts)
{
}
