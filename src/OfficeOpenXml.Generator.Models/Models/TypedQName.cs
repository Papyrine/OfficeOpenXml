// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public sealed record TypedQName(QName Type, QName QName) :
    IComparable<TypedQName>
{
    public int CompareTo(TypedQName? other)
    {
        if (other is null)
        {
            return 1;
        }

        var first = Type.CompareTo(other.Type);

        if (first != 0)
        {
            return first;
        }

        return QName.CompareTo(other.QName);
    }

    public static TypedQName Parse(string input)
    {
        var split = input.Split('/');

        if (split.Length == 2)
        {
            return new(split[0], split[1]);
        }

        throw new FormatException("Invalid TypedQName");
    }

    public override string ToString() => $"{Type}/{QName}";

    public static implicit operator TypedQName(string typed) => Parse(typed);
}
