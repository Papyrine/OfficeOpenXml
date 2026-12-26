// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaAttribute
{
    public required QName QName { get; init; }

    public string PropertyName
    {
        get
        {
            if (field is null && QName.Name is not null)
            {
                field = QName.Name[..1].ToUpperInvariant() + QName.Name[1..];
            }

            return field ?? string.Empty;
        }
        init;
    }

    public required string Type { get; init; }

    public OfficeVersion Version { get; init; }

    public required string PropertyComments { get; init; }

    public IReadOnlyList<Validator> Validators { get; init; } = [];
}
