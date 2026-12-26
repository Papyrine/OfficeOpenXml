// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class ParticleVersion
{
    public int Min { get; init; }

    public int Max { get; init; }

    public bool IncludeVersion { get; init; }

    public OfficeVersion Version { get; init; }
}
