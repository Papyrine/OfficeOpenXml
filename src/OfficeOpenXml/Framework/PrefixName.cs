// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

internal readonly struct PrefixName
{
    public PrefixName(string prefix, string name)
    {
        Prefix = prefix;
        Name = name;
    }

    public string Prefix { get; }

    public string Name { get; }

    public static PrefixName Parse(string name)
    {
        var idx = name.IndexOf(':', StringComparison.Ordinal);

        if (((idx == -1) || (idx == 0)) || ((name.Length - 1) == idx))
        {
            var start = idx + 1;

            return new(string.Empty, name[start..]);
        }
        else
        {
            var prefix = name[..idx];
            var localName = name[(idx + 1)..];

            return new(prefix, localName);
        }
    }
}
