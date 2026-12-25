// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaAttribute
{
    string? propertyName;

    public QName QName { get; set; } = null!;

    public string PropertyName
    {
        get
        {
            if (propertyName is null && QName.Name is not null)
            {
                propertyName = QName.Name[..1].ToUpperInvariant() + QName.Name[1..];
            }

            return propertyName ?? string.Empty;
        }
        set => propertyName = value;
    }

    public string Type { get; set; } = null!;

    public OfficeVersion Version { get; set; }

    public string PropertyComments { get; set; } = null!;

    public IEnumerable<Validator> Validators { get; set; } = [];
}
