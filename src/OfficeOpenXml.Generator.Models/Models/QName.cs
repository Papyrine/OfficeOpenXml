// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Models;

public sealed record QName : IComparable<QName>
{
    public QName(string prefix, string name)
    {
        Prefix = prefix;
        Name = name;
    }

    public string Prefix { get; set; } = null!;

    public string Name { get; set; } = null!;

    public bool IsEmpty => string.IsNullOrEmpty(Name);

    public override string ToString() => (Prefix, Name) switch
    {
        (string p, string n) when string.IsNullOrEmpty(p) => n,
        (string p, string n) => $"{p}:{n}",
        (string p, null) => p,
        _ => string.Empty,
    };

    public bool Equals(QName other) =>
        string.Equals(Prefix, other.Prefix, StringComparison.Ordinal) &&
        string.Equals(Name, other.Name, StringComparison.Ordinal);

    public override int GetHashCode() => (Prefix, Name).GetHashCode();

    public static QName Parse(string input)
    {
        var idx = input.IndexOf(':');

        if (idx < 0)
        {
            return new(string.Empty, input);
        }

        return new(input[..idx], input[(idx + 1)..]);
    }

    // By ordinal, as everything the generator sorts, so that the generated files don't depend on the culture
    // of the computer. In Danish, "aa" comes after "z".
    public int CompareTo(QName other)
    {
        var prefix = string.CompareOrdinal(Prefix, other.Prefix);

        if (prefix != 0)
        {
            return prefix;
        }

        return string.CompareOrdinal(Name, other.Name);
    }

    public static implicit operator string(QName qname) => qname.ToString();

    public static implicit operator QName(string qname) => Parse(qname);
}
