// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

readonly record struct OpenXmlSchemaType(OpenXmlQualifiedName Name, OpenXmlQualifiedName Type) : IComparable<OpenXmlSchemaType>
{
    public int CompareTo(OpenXmlSchemaType other)
    {
        var nameCompare = Name.CompareTo(other.Name);

        if (nameCompare != 0)
        {
            return nameCompare;
        }

        return Type.CompareTo(other.Type);
    }

    public override string ToString() => $"{Type}/{Name}";

    public static bool operator <(OpenXmlSchemaType left, OpenXmlSchemaType right) => left.CompareTo(right) < 0;

    public static bool operator >(OpenXmlSchemaType left, OpenXmlSchemaType right) => left.CompareTo(right) > 0;

    public static bool operator <=(OpenXmlSchemaType left, OpenXmlSchemaType right) => left.CompareTo(right) <= 0;

    public static bool operator >=(OpenXmlSchemaType left, OpenXmlSchemaType right) => left.CompareTo(right) >= 0;
}
