using System.Text.RegularExpressions;

namespace OfficeOpenXml.Tests.Validation;

/// <summary>
/// Compares <see cref="SchemaPattern"/> with the regular expressions that it stands for.
/// </summary>
public class SchemaPatternTests
{
    /// <summary>
    /// Values that match one of the patterns. Each is also tried with one character removed, added or replaced.
    /// </summary>
    static readonly string[] examples =
    [
        "",
        "a.b",
        "_a1",
        "\\a",
        "Sheet 1",
        "é_1é",
        "0101",
        "00FFab12",
        "0x00FFab12",
        "0x0100112233445566778899aabbccddeeff10ff",
        "01234567-89AB-CDEF-0123-456789ABCDEF",
        "{01234567-89AB-CDEF-0123-456789ABCDEF}",
        "{01234567-89ab-cdef-0123-456789abcdef}",
        " \t{01234567-89ab-cdef-0123-456789abcdef}\r\n",
        "1mm",
        "12.5cm",
        "-1.25in",
        "3pt",
        "4pc",
        "5pi",
        "1%",
        "-12.5%",
        "-100%",
        "1,2",
        "-10,-20",
        "1.2345",
        " .1234 ",
        "0",
        "1000",
        "120000",
        "169093pt",
        "108999pt",
        "_123456789",
        "_2147483647",
        "_x0000_s1025",
        "_x0000_s268435456"
    ];

    /// <summary>
    /// Around the ends of the ranges in the patterns, and digits, letters and whitespace that aren't ASCII.
    /// </summary>
    const string characters = "0189/afgzAFGZ@[]_.,-%{}:?*'\\px \t\r\n\u0663\u00A0\u2028\u00E9\u0080\u007F";

    [Test]
    public async Task MatchesLikeTheRegularExpressions()
    {
        var values = Values();
        var differences = new List<string>();
        var patterns = PatternsInTheSchema();

        await Assert.That(patterns).IsNotEmpty();

        foreach (var pattern in patterns)
        {
            var isMatch = SchemaPattern.Find(pattern);
            var expression = new Regex($@"\A{pattern}\z", RegexOptions.Compiled | RegexOptions.CultureInvariant);

            // Semantic validation uses these anchors instead
            var constraint = new AttributeValuePatternConstraint(default, pattern);
            var constraintExpression = new Regex($"^{pattern}$", RegexOptions.Compiled);

            var matches = 0;

            foreach (var value in values)
            {
                var expected = expression.IsMatch(value);

                if (expected)
                {
                    matches++;
                }

                if (isMatch(value) != expected ||
                    constraint.IsMatch(value) != constraintExpression.IsMatch(value))
                {
                    differences.Add($"{pattern} with {Escape(value)}");
                }
            }

            // Otherwise the values say little about this pattern
            await Assert.That(matches).IsGreaterThan(0);
            await Assert.That(matches).IsLessThan(values.Count);
        }

        await Assert.That(differences).IsEmpty();
    }

    [Test]
    public async Task MatchesEveryCharacterLikeTheRegularExpressions()
    {
        // What counts as a digit, a letter or whitespace depends on the version of Unicode that .NET has
        var differences = new List<string>();

        foreach (var pattern in PatternsInTheSchema())
        {
            var isMatch = SchemaPattern.Find(pattern);
            var expression = new Regex($@"\A{pattern}\z", RegexOptions.Compiled | RegexOptions.CultureInvariant);

            for (var i = 0; i <= char.MaxValue; i++)
            {
                var character = (char) i;

                foreach (var value in (string[]) [$"{character}", $"a{character}", $"{character}.1234", $"_{character}", $"{character}%"])
                {
                    if (isMatch(value) != expression.IsMatch(value))
                    {
                        differences.Add($"{pattern} with {Escape(value)}");
                    }
                }
            }
        }

        await Assert.That(differences).IsEmpty();
    }

    [Test]
    public async Task APatternWithoutCodeThrows()
    {
        var exception = await Assert.That(() => SchemaPattern.Find("[0-9]+")).Throws<InvalidOperationException>();

        await Assert.That(exception!.Message).Contains("[0-9]+");
    }

    static HashSet<string> Values()
    {
        var values = new HashSet<string>(StringComparer.Ordinal);

        foreach (var example in examples)
        {
            values.Add(example);

            for (var i = 0; i <= example.Length; i++)
            {
                var removed = i < example.Length ? example.Remove(i, 1) : example;
                values.Add(removed);

                foreach (var character in characters)
                {
                    values.Add(example.Insert(i, character.ToString()));
                    values.Add(removed.Insert(i, character.ToString()));
                }
            }
        }

        AddNumbersAround(values, "_", "2147483647", string.Empty);
        AddNumbersAround(values, "_x0000_s", "268435456", string.Empty);
        AddNumbersAround(values, "_x0000_s", "1025", string.Empty);
        AddNumbersAround(values, string.Empty, "169093", "pt");

        for (var i = 0; i < 180_000; i += 97)
        {
            values.Add($"{i}pt");
        }

        return values;
    }

    /// <summary>
    /// Adds numbers that start as the limit does, and then have another digit in each place.
    /// </summary>
    static void AddNumbersAround(HashSet<string> values, string prefix, string limit, string suffix)
    {
        for (var i = 0; i < limit.Length; i++)
        {
            for (var digit = '0'; digit <= '9'; digit++)
            {
                foreach (var other in "09\u0663")
                {
                    values.Add(prefix + limit.Remove(i) + digit + new string(other, limit.Length - i - 1) + suffix);
                }
            }
        }
    }

    static List<string> PatternsInTheSchema()
    {
        var patterns = new HashSet<string>(StringComparer.Ordinal);

        foreach (var file in Directory.GetFiles(RepositoryFolder.PathOf("src/generated"), "*.cs"))
        {
            foreach (var line in File.ReadLines(file))
            {
                if (line.Contains("new AttributeValuePatternConstraint("))
                {
                    patterns.Add(Regex.Match(line, "@\"([^\"]*)\"").Groups[1].Value);
                }

                foreach (Match match in Regex.Matches(line, "Pattern = \\(\"([^\"]*)\"\\)"))
                {
                    patterns.Add(match.Groups[1].Value.Replace(@"\\", @"\"));
                }
            }
        }

        return [.. patterns.OrderBy(_ => _, StringComparer.Ordinal)];
    }

    static string Escape(string value) =>
        string.Concat(value.Select(_ => _ is >= ' ' and <= '~' ? _.ToString() : $"\\u{(int) _:X4}"));
}
