// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public class SchemaEnumFacet
{
    public OfficeVersion Version { get; init; }

    public string Comments
    {
        get => field ?? Value;
        init;
    }

    public required string Value { get; init; }

    public string Name
    {
        get => field ?? CreateName(Value);
        init;
    }

    static string CreateName(string value)
    {
        var sb = new StringBuilder();

        sb.Append(char.ToUpper(value[0]));
        sb.Append(value, 1, value.Length - 1);
        sb.Replace(" ", string.Empty);
        sb.Replace("-", string.Empty);

        return sb.ToString();
    }
}
