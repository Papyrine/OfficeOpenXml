/// <summary>
/// The regular expressions in the schema, written as code. As compiled regular expressions, they took 13 to 15 ms of
/// validating the first document in a process. Each method has to accept what its regular expression does, which
/// <c>SchemaPatternTests</c> checks for every pattern in the generated code.
/// </summary>
/// <remarks>
/// <c>\d</c> isn't the same as <c>[0-9]</c>: it accepts the digits of every script, as <see cref="char.IsDigit(char)"/> does.
/// </remarks>
static class SchemaPattern
{
    /// <summary>
    /// Finds the code that checks whether a whole value matches the pattern.
    /// </summary>
    public static Func<string, bool> Find(string pattern) =>
        pattern switch
        {
            // Text
            "[^,]*" => static _ => _.IndexOf(',', StringComparison.Ordinal) < 0,
            ".{1}" => static _ => _ is [not '\n'],
            @"[^\d].*" => IsProgId,
            @"[a-zA-Z_\\][a-zA-Z0-9_.]*" => IsDefinedName,
            @"[^'*\[\]/\\:?]{1}[^*\[\]/\\:?]*" => IsSheetName,
            @"[\p{L}\P{IsBasicLatin}][_\d\p{L}\P{IsBasicLatin}]*" => IsCodeName,

            // Hexadecimal and binary
            "[01]*" => IsBinary,
            "[0-9a-fA-F]*" => static _ => IsHex(_, 0, _.Length),
            "[0-9a-fA-F]{8}" => static _ => _.Length == 8 && IsHex(_, 0, 8),
            "0x[0-9A-Fa-f]{8}" => static _ => _.Length == 10 && HasHexPrefix(_) && IsHex(_, 2, 10),
            "0x([0-9A-Fa-f][1-9A-Fa-f]|[1-9A-Fa-f][0-9A-Fa-f]|00[0-9A-Fa-f]{32})*" => IsHexWithZerosBeforeBlocks,

            // Guids
            @"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}" => static _ => IsGuidInBraces(_, 0, _.Length, upperCase: true),
            @"\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}" => static _ => IsGuidInBraces(_, 0, _.Length),
            @"\s*\{[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}\}\s*" => IsGuidInBracesAndWhitespace,
            "[a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12}" or
                @"[0-9a-fA-F]{8}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{4}\-[0-9a-fA-F]{12}" => static _ => IsGuid(_, 0, _.Length),

            // Numbers
            @"[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)" => static _ => IsUnitAt(_, SkipNumber(_, 0)),
            @"-?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)" => static _ => IsUnitAt(_, SkipNumber(_, SkipMinus(_, 0))),
            @"-?[0-9]+(\.[0-9]+)?%" => static _ => IsPercentAt(_, SkipNumber(_, SkipMinus(_, 0))),
            @"-?(\d{1,2}|100)%" => IsPercentUpTo100,
            "-?[0-9]+,-?[0-9]+" => IsPairOfIntegers,
            @"\s*[0-9]*\.[0-9]{4}\s*" => HasFourDecimals,
            "(0|[1-9][0-9]*000)" => IsMultipleOf1000,
            @"(\d{1,5}|1[0-6][0-8]\d{3}|1690[0-8]\d|16909[0-3])pt" => IsPointsUpTo169093,
            @"_(\d{1,9}|1\d{9}|20\d{8}|21[0-3]\d{7}|214[0-6]\d{6}|2147[0-3]\d{5}|21474[0-7]\d{4}|214748[0-2]\d{3}|2147483[0-5]\d{2}|21474836[0-3]\d|214748364[0-7])" => IsObjectId,
            "_x0000_s(102[5-9]|10[3-9][0-9]|1[1-9][0-9]{2}|[1-9][0-9]{3,7}|1[0-9]{8}|2[0-5][0-9]{7}|26[0-7][0-9]{6}|268[0-3][0-9]{5}|2684[0-2][0-9]{4}|26843[0-4][0-9]{3}|268435[0-3][0-9]{2}|2684354[0-4][0-9]|26843545[0-6])" => IsShapeId,

            _ => throw new InvalidOperationException($"There is no code for the pattern '{pattern}'. Add it to {nameof(SchemaPattern)}.")
        };

    static bool IsProgId(string value)
    {
        if (value.Length == 0 ||
            char.IsDigit(value[0]))
        {
            return false;
        }

        for (var i = 1; i < value.Length; i++)
        {
            if (value[i] == '\n')
            {
                return false;
            }
        }

        return true;
    }

    static bool IsDefinedName(string value)
    {
        if (value.Length == 0 ||
            !(char.IsAsciiLetter(value[0]) || value[0] is '_' or '\\'))
        {
            return false;
        }

        for (var i = 1; i < value.Length; i++)
        {
            if (!(char.IsAsciiLetterOrDigit(value[i]) || value[i] is '_' or '.'))
            {
                return false;
            }
        }

        return true;
    }

    static bool IsSheetName(string value)
    {
        // An apostrophe is only invalid at the start
        if (value.Length == 0 ||
            value[0] == '\'')
        {
            return false;
        }

        foreach (var character in value)
        {
            if (character is '*' or '[' or ']' or '/' or '\\' or ':' or '?')
            {
                return false;
            }
        }

        return true;
    }

    // Everything that isn't ASCII is valid, so only the letters and digits of ASCII are left to check
    static bool IsCodeName(string value)
    {
        if (value.Length == 0 ||
            !(char.IsAsciiLetter(value[0]) || value[0] > '\x7F'))
        {
            return false;
        }

        for (var i = 1; i < value.Length; i++)
        {
            if (!(char.IsAsciiLetterOrDigit(value[i]) || value[i] is '_' or > '\x7F'))
            {
                return false;
            }
        }

        return true;
    }

    static bool IsBinary(string value)
    {
        foreach (var character in value)
        {
            if (character is not ('0' or '1'))
            {
                return false;
            }
        }

        return true;
    }

    static bool HasHexPrefix(string value) => value is ['0', 'x', ..];

    static bool IsHex(string value, int start, int end)
    {
        for (var i = start; i < end; i++)
        {
            if (!char.IsAsciiHexDigit(value[i]))
            {
                return false;
            }
        }

        return true;
    }

    // Bytes, where a zero has another 16 after it
    static bool IsHexWithZerosBeforeBlocks(string value)
    {
        if (!HasHexPrefix(value))
        {
            return false;
        }

        var start = 2;

        while (start < value.Length)
        {
            var isZero = string.CompareOrdinal(value, start, "00", 0, 2) == 0;
            var end = start + (isZero ? 34 : 2);

            if (end > value.Length ||
                !IsHex(value, start, end))
            {
                return false;
            }

            start = end;
        }

        return true;
    }

    static bool IsGuid(string value, int start, int end, bool upperCase = false)
    {
        if (end - start != 36)
        {
            return false;
        }

        for (var i = 0; i < 36; i++)
        {
            var character = value[start + i];

            var isValid = i is 8 or 13 or 18 or 23
                ? character == '-'
                : upperCase
                    ? char.IsAsciiHexDigitUpper(character)
                    : char.IsAsciiHexDigit(character);

            if (!isValid)
            {
                return false;
            }
        }

        return true;
    }

    static bool IsGuidInBraces(string value, int start, int end, bool upperCase = false) =>
        end - start == 38 &&
        value[start] == '{' &&
        value[end - 1] == '}' &&
        IsGuid(value, start + 1, end - 1, upperCase);

    static bool IsGuidInBracesAndWhitespace(string value)
    {
        var (start, end) = WithoutWhitespace(value);

        return IsGuidInBraces(value, start, end);
    }

    static bool HasFourDecimals(string value)
    {
        var (start, end) = WithoutWhitespace(value);
        var point = SkipDigits(value, start);

        return end - point == 5 &&
               value[point] == '.' &&
               SkipDigits(value, point + 1) == end;
    }

    static (int Start, int End) WithoutWhitespace(string value)
    {
        var start = 0;
        var end = value.Length;

        while (start < end && char.IsWhiteSpace(value[start]))
        {
            start++;
        }

        while (end > start && char.IsWhiteSpace(value[end - 1]))
        {
            end--;
        }

        return (start, end);
    }

    static int SkipDigits(string value, int start)
    {
        while (start < value.Length && char.IsAsciiDigit(value[start]))
        {
            start++;
        }

        return start;
    }

    static int SkipMinus(string value, int start) =>
        start < value.Length && value[start] == '-' ? start + 1 : start;

    /// <summary>
    /// Gets the position after a number such as 1 or 1.5, or -1 when there isn't one.
    /// </summary>
    static int SkipNumber(string value, int start)
    {
        var end = SkipDigits(value, start);

        if (end == start)
        {
            return -1;
        }

        if (end < value.Length && value[end] == '.')
        {
            var fraction = SkipDigits(value, end + 1);

            if (fraction > end + 1)
            {
                return fraction;
            }
        }

        return end;
    }

    static bool IsUnitAt(string value, int start) =>
        start >= 0 &&
        start == value.Length - 2 &&
        (value[start], value[start + 1]) is ('m', 'm') or ('c', 'm') or ('i', 'n') or ('p', 't' or 'c' or 'i');

    static bool IsPercentAt(string value, int start) =>
        start >= 0 &&
        start == value.Length - 1 &&
        value[start] == '%';

    static bool IsPercentUpTo100(string value)
    {
        if (value is not [.., '%'])
        {
            return false;
        }

        var start = SkipMinus(value, 0);
        var end = value.Length - 1;

        return (end - start) switch
        {
            1 or 2 => AreDigits(value, start, end),
            3 => string.CompareOrdinal(value, start, "100", 0, 3) == 0,
            _ => false
        };
    }

    static bool IsPairOfIntegers(string value)
    {
        var start = SkipMinus(value, 0);
        var comma = SkipDigits(value, start);

        if (comma == start ||
            comma == value.Length ||
            value[comma] != ',')
        {
            return false;
        }

        start = SkipMinus(value, comma + 1);

        return start < value.Length &&
               SkipDigits(value, start) == value.Length;
    }

    static bool IsMultipleOf1000(string value) =>
        value == "0" ||
        (value.Length > 3 &&
         value[0] != '0' &&
         SkipDigits(value, 0) == value.Length &&
         value.EndsWith("000", StringComparison.Ordinal));

    // The pattern doesn't accept every number up to 169093: those from 109000 to 109999 are missing, and the same for
    // the other ten thousands
    static bool IsPointsUpTo169093(string value)
    {
        if (value is not [.., 'p', 't'])
        {
            return false;
        }

        return (value.Length - 2) switch
        {
            >= 1 and <= 5 => AreDigits(value, 0, value.Length - 2),
            6 => value switch
            {
                ['1', >= '0' and <= '6', >= '0' and <= '8', ..] => AreDigits(value, 3, 6),
                ['1', '6', '9', '0', >= '0' and <= '8', ..] => AreDigits(value, 5, 6),
                ['1', '6', '9', '0', '9', >= '0' and <= '3', ..] => true,
                _ => false
            },
            _ => false
        };
    }

    // Up to int.MaxValue. A shorter number can start with zeros.
    static bool IsObjectId(string value)
    {
        const string maximum = "2147483647";

        if (value is not ['_', _, ..] ||
            value.Length > maximum.Length + 1)
        {
            return false;
        }

        if (value.Length <= maximum.Length)
        {
            return AreDigits(value, 1, value.Length);
        }

        if (value[1] == '0')
        {
            return false;
        }

        for (var i = 0; i < maximum.Length; i++)
        {
            var character = value[i + 1];

            if (character == maximum[i])
            {
                continue;
            }

            // The number is smaller, whatever its other digits are
            return char.IsAsciiDigit(character) &&
                   character < maximum[i] &&
                   AreDigits(value, i + 2, value.Length);
        }

        return true;
    }

    // From 1000 to 268435456. The pattern was probably meant to start at 1025.
    static bool IsShapeId(string value)
    {
        const string prefix = "_x0000_s";
        const string maximum = "268435456";

        var length = value.Length - prefix.Length;

        return length is >= 4 and <= 9 &&
               value.StartsWith(prefix, StringComparison.Ordinal) &&
               value[prefix.Length] != '0' &&
               SkipDigits(value, prefix.Length) == value.Length &&
               (length < maximum.Length || string.CompareOrdinal(value, prefix.Length, maximum, 0, length) <= 0);
    }

    static bool AreDigits(string value, int start, int end)
    {
        for (var i = start; i < end; i++)
        {
            if (!char.IsDigit(value[i]))
            {
                return false;
            }
        }

        return true;
    }
}
