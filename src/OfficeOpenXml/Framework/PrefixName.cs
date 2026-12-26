// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

readonly struct PrefixName(string prefix, string name)
{
    public string Prefix { get; } = prefix;

    public string Name { get; } = name;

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

    /// <summary>
    /// Parses a name that has to have a prefix: exactly one colon, between the prefix and the name. Unlike
    /// <see cref="Parse"/>, a name without a colon or with more than one isn't accepted. Either part can be empty, so
    /// <c>:name</c> and <c>prefix:</c> are. This is what <c>Split(':')</c> with a check for two parts did, without
    /// the array.
    /// </summary>
    public static bool TryParsePrefixed(string name, out PrefixName result)
    {
        var index = name.IndexOf(':', StringComparison.Ordinal);

        if (index < 0)
        {
            result = default;
            return false;
        }

        for (var i = index + 1; i < name.Length; i++)
        {
            if (name[i] == ':')
            {
                result = default;
                return false;
            }
        }

        result = new(name[..index], name[(index + 1)..]);
        return true;
    }
}
