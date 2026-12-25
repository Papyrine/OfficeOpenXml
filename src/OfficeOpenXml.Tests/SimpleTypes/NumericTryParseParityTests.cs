// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;

namespace OfficeOpenXml.Tests.SimpleTypes;

/// <summary>
/// <c>HasValue</c> and validation read numbers without exceptions. They have to accept exactly what the
/// <see cref="XmlConvert"/> method behind <c>Value</c> accepts.
/// </summary>
public class NumericTryParseParityTests
{
    // One test for all of them, because some have characters that test reports can't show
    static readonly string[] inputs =
    [
        "0", "1", "-1", "+1", "-0", "+0", "127", "128", "-128", "-129", "255", "256",
        "32767", "32768", "-32768", "-32769", "65535", "65536",
        "2147483647", "2147483648", "-2147483648", "-2147483649", "4294967295", "4294967296",
        "9223372036854775807", "9223372036854775808", "-9223372036854775808", "18446744073709551615", "18446744073709551616",
        " 12", "12 ", " 12 ", "\t12\r\n", "\v12", "\f12", "\u00A012", "12\u00A0",
        "1.0", "1.5", ".5", "5.", "-1.5", "1e3", "1E3", "0x10", "1,000", "1 000", "--1", "+-1", "- 1",
        "\u22121", "\u0661", "12pt", "auto", "NaN", "INF", string.Empty, " ",
        "79228162514264337593543950335", "79228162514264337593543950336", "0.0000000000000000000000000001"
    ];

    [Test]
    public Task ByteMatchesXmlConvert() => AssertParity<ByteValue, byte>(XmlConvert.ToByte);

    [Test]
    public Task SByteMatchesXmlConvert() => AssertParity<SByteValue, sbyte>(XmlConvert.ToSByte);

    [Test]
    public Task Int16MatchesXmlConvert() => AssertParity<Int16Value, short>(XmlConvert.ToInt16);

    [Test]
    public Task Int32MatchesXmlConvert() => AssertParity<Int32Value, int>(XmlConvert.ToInt32);

    [Test]
    public Task Int64MatchesXmlConvert() => AssertParity<Int64Value, long>(XmlConvert.ToInt64);

    [Test]
    public Task IntegerMatchesXmlConvert() => AssertParity<IntegerValue, long>(XmlConvert.ToInt64);

    [Test]
    public Task UInt16MatchesXmlConvert() => AssertParity<UInt16Value, ushort>(XmlConvert.ToUInt16);

    [Test]
    public Task UInt32MatchesXmlConvert() => AssertParity<UInt32Value, uint>(XmlConvert.ToUInt32);

    [Test]
    public Task UInt64MatchesXmlConvert() => AssertParity<UInt64Value, ulong>(XmlConvert.ToUInt64);

    [Test]
    public Task DecimalMatchesXmlConvert() => AssertParity<DecimalValue, decimal>(XmlConvert.ToDecimal);

    static async Task AssertParity<TValue, T>(Func<string, T> xmlConvert)
        where TValue : OpenXmlSimpleValue<T>, new()
        where T : struct
    {
        var differences = new List<string>();

        foreach (var input in inputs)
        {
            T? expected;

            try
            {
                expected = xmlConvert(input);
            }
            catch (Exception exception) when (exception is FormatException or OverflowException)
            {
                expected = null;
            }

            var value = new TValue
            {
                InnerText = input
            };
            T? actual = value.HasValue ? value.Value : null;

            if (!Nullable.Equals(expected, actual) || value.IsValid != expected.HasValue)
            {
                differences.Add($"'{input}': XmlConvert reads {Describe(expected)}, the value reads {Describe(actual)} and IsValid is {value.IsValid}");
            }
        }

        await Assert.That(differences).IsEmpty();
    }

    static string Describe<T>(T? value)
        where T : struct =>
        value?.ToString() ?? "nothing";
}
