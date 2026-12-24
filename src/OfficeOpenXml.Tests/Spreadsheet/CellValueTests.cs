// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Globalization;
using OfficeOpenXml.Spreadsheet;

namespace OfficeOpenXml.Tests
{
    public class CellValueTests
    {
        [Test]
        public async Task CellDateTimeTest()
        {
            var dt = new DateTime(2017, 11, 28, 12, 25, 2);
            var value = new CellValue(dt);

            await Assert.That(value.Text).IsEqualTo("2017-11-28T12:25:02.000");

            await Assert.That(value.TryGetDateTime(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(dt);
        }

        [Test]
        public async Task CellDateTimeOffsetTest()
        {
            var dt = new DateTimeOffset(2017, 11, 28, 12, 25, 2, TimeSpan.Zero);
            var value = new CellValue(dt);

            await Assert.That(value.Text).IsEqualTo("2017-11-28T12:25:02.000+00:00");

            await Assert.That(value.TryGetDateTimeOffset(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(dt);
        }

        [Test]
        public async Task CellDateTimeWithMillisecondsTest()
        {
            var dt = new DateTime(2017, 11, 28, 12, 25, 2).AddMilliseconds(123);
            var value = new CellValue(dt);

            await Assert.That(value.Text).IsEqualTo("2017-11-28T12:25:02.123");

            await Assert.That(value.TryGetDateTime(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(dt);
        }

        [Test]
        public async Task CellDateTimeOffsetWithMillisecondsTest()
        {
            var dt = new DateTimeOffset(2017, 11, 28, 12, 25, 2, TimeSpan.Zero).AddMilliseconds(123);
            var value = new CellValue(dt);

            await Assert.That(value.Text).IsEqualTo("2017-11-28T12:25:02.123+00:00");
            await Assert.That(value.TryGetDateTimeOffset(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(dt);
        }

        [Arguments(-1.5)]
        [Arguments(-1.0)]
        [Arguments(0.0)]
        [Arguments(1.0)]
        [Arguments(1.5)]
        [Test]
        public async Task CellDoubleTest(double num)
        {
            var value = new CellValue(num);
            var valueString = num.ToString(CultureInfo.InvariantCulture);

            await Assert.That(value.Text).IsEqualTo(valueString);
            await Assert.That(value.InnerText).IsEqualTo(valueString);
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{valueString}</x:v>");
            await Assert.That(value.TryGetDouble(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(num);
        }

        [Arguments("fr-FR")]
        [Arguments("de-DE")]
        [Arguments("zh-CH")]
        [Arguments("ru-RU")]
        [Arguments("en-US")]
        [Arguments("tr-TR")]
        [Arguments("ar-EG")]
        [Arguments("fa-IR")]
        [Test]
        public async Task CellDoubleCultureTest(string culture)
        {
            // Change current culture
            using (new CultureInfoTester(culture))
            {
                // Set to a double value
                var num = 103.2;
                var value = new CellValue(num);

                // Ensure that thread culture is not used.
                await Assert.That(value.Text).IsEqualTo("103.2");
                await Assert.That(value.InnerText).IsEqualTo("103.2");
            }
        }

        [Arguments("987.6E+30", 9.876E+32)]
        [Arguments("-12.34E-20", -1.234E-19)]
        [Test]
        public async Task CellDoubleTestExponential(string num, double expected)
        {
            var value = new CellValue(num);

            await Assert.That(value.Text).IsEqualTo(num);
            await Assert.That(value.InnerText).IsEqualTo(num);
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{num}</x:v>");
            await Assert.That(value.TryGetDouble(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        [Arguments(null)]
        [Arguments("")]
        [Arguments("other")]
        [Test]
        public async Task CellDoubleTestFalse(string input)
        {
            var value = new CellValue
            {
                Text = input
            };

            await Assert.That(value.TryGetDouble(out _)).IsFalse();
        }

        [Arguments(int.MinValue)]
        [Arguments(int.MinValue + 1)]
        [Arguments(-1)]
        [Arguments(0)]
        [Arguments(1)]
        [Arguments(int.MaxValue - 1)]
        [Arguments(int.MaxValue)]
        [Test]
        public async Task CellIntTest(int num)
        {
            var value = new CellValue(num);

            await Assert.That(value.Text).IsEqualTo(num.ToString());
            await Assert.That(value.InnerText).IsEqualTo(num.ToString());
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{num}</x:v>");
            await Assert.That(value.TryGetInt(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(num);
        }

        [Arguments("987E+5", 98700000)]
        [Test]
        public async Task CellIntTestExponential(string num, int expected)
        {
            var value = new CellValue(num);

            await Assert.That(value.Text).IsEqualTo(num);
            await Assert.That(value.InnerText).IsEqualTo(num);
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{num}</x:v>");
            await Assert.That(value.TryGetInt(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        [Arguments(null)]
        [Arguments("")]
        [Arguments("other")]
        [Test]
        public async Task CellIntTestNegative(string input)
        {
            var value = new CellValue
            {
                Text = input
            };

            await Assert.That(value.TryGetInt(out _)).IsFalse();
        }

        [MethodDataSource(nameof(DecimalTests))]
        [Test]
        public async Task CellDecimalTest(decimal num)
        {
            var value = new CellValue(num);

            await Assert.That(value.Text).IsEqualTo(num.ToString());
            await Assert.That(value.InnerText).IsEqualTo(num.ToString());
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{num}</x:v>");
            await Assert.That(value.TryGetDecimal(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(num);
        }

        [Arguments("987.6E+8", 9.876E+10)]
        [Arguments("-12.34E-7", -1.234E-6)]
        [Test]
        public async Task CellDecimalTestExponential(string num, decimal expected)
        {
            var value = new CellValue(num);

            await Assert.That(value.Text).IsEqualTo(num);
            await Assert.That(value.InnerText).IsEqualTo(num);
            await Assert.That(value.OuterXml).IsEqualTo(@$"<x:v xmlns:x=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">{num}</x:v>");
            await Assert.That(value.TryGetDecimal(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        [Arguments(null)]
        [Arguments("")]
        [Arguments("other")]
        [Test]
        public async Task CellDecimalTestNegative(string input)
        {
            var value = new CellValue
            {
                Text = input
            };

            await Assert.That(value.TryGetDecimal(out _)).IsFalse();
        }

        [Arguments("fr-FR")]
        [Arguments("de-DE")]
        [Arguments("zh-CH")]
        [Arguments("ru-RU")]
        [Arguments("en-US")]
        [Arguments("tr-TR")]
        [Arguments("ar-EG")]
        [Arguments("fa-IR")]
        [Test]
        public async Task CellDecimalCultureTest(string culture)
        {
            // Change current culture
            using (new CultureInfoTester(culture))
            {
                // Set to a decimal value
                var num = 6049.9M;
                var value = new CellValue(num);

                // Ensure that thread culture is not used.
                await Assert.That(value.Text).IsEqualTo("6049.9");
                await Assert.That(value.InnerText).IsEqualTo("6049.9");
            }
        }

        [Arguments("0", false)]
        [Arguments("false", false)]
        [Arguments("1", true)]
        [Arguments("true", true)]
        [Test]
        public async Task CellBooleanTest(string input, bool expected)
        {
            var value = new CellValue
            {
                Text = input
            };

            await Assert.That(value.TryGetBoolean(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        [Arguments(false, false)]
        [Arguments(true, true)]
        [Test]
        public async Task CellBooleanConstructorTest(bool input, bool expected)
        {
            var value = new CellValue(input);

            await Assert.That(value.TryGetBoolean(out var result)).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        [Arguments(null)]
        [Arguments("")]
        [Arguments("other")]
        [Arguments("False")]
        [Arguments("True")]
        [Test]
        public async Task CellBooleanTestNegative(string input)
        {
            var value = new CellValue
            {
                Text = input
            };

            await Assert.That(value.TryGetBoolean(out _)).IsFalse();
        }

        static readonly decimal[] _decimalValues =
        [
            decimal.MinValue,
            decimal.MinValue + 1,
            -1M,
            0M,
            1M,
            decimal.MaxValue - 1,
            decimal.MaxValue,
        ];

        public static IEnumerable<decimal> DecimalTests() => _decimalValues;
    }
}
