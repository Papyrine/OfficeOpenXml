// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class Int32ValueTests : OpenXmlComparableSimpleValueTests<int>
{
    protected override OpenXmlComparableSimpleValue<int> Create(int input) => new Int32Value(input);

    protected override int[] Values => [int.MinValue, int.MinValue + 1, int.MaxValue - 1, int.MaxValue];

    public Int32ValueTests()
    {
        SmallValue1 = new Int32Value(10);
        SmallValue2 = new Int32Value(10);
        LargeValue = new Int32Value(20);
    }

    // Percentage attributes, such as the thresh of a:biLevel, are a number of 1000ths of a percent, or a percentage
    // such as "50%". Strict documents have the second form.
    [Test]
    [Arguments("50%", 50000)]
    [Arguments("100%", 100000)]
    [Arguments("0%", 0)]
    [Arguments("0.5%", 500)]
    [Arguments("-25%", -25000)]
    [Arguments("12.3456%", 12346)]
    [Arguments("-12.3456%", -12346)]
    [Arguments("2147483.647%", int.MaxValue)]
    [Arguments("-2147483.648%", int.MinValue)]
    [Arguments("12345", 12345)]
    public async Task ReadsNumbersAndPercentages(string input, int expected)
    {
        var value = new Int32Value
        {
            InnerText = input
        };

        await Assert.That(value.HasValue).IsTrue();
        await Assert.That(value.Value).IsEqualTo(expected);
        await Assert.That(new Int32Value
        {
            InnerText = input
        }.Value).IsEqualTo(expected);
        await Assert.That(value.InnerText).IsEqualTo(input);
    }

    [Test]
    [Arguments("%")]
    [Arguments("NaN%")]
    [Arguments("Infinity%")]
    [Arguments("-Infinity%")]
    [Arguments("1e3%")]
    [Arguments(" 50%")]
    [Arguments("50 %")]
    [Arguments("50% ")]
    [Arguments("abc%")]
    public async Task InvalidPercentageThrowsFormatException(string input)
    {
        var value = new Int32Value
        {
            InnerText = input
        };

        await Assert.That(value.HasValue).IsFalse();
        Assert.ThrowsExactly<FormatException>(() => _ = value.Value);
    }

    [Test]
    [Arguments("2147484%")]
    [Arguments("-2147484%")]
    [Arguments("2147483.6475%")]
    [Arguments("99999999999999999999999999999999%")]
    public async Task PercentageOutOfRangeThrowsOverflowException(string input)
    {
        var value = new Int32Value
        {
            InnerText = input
        };

        await Assert.That(value.HasValue).IsFalse();
        Assert.ThrowsExactly<OverflowException>(() => _ = value.Value);
    }

    [Test]
    [Arguments("50%", false)]
    [Arguments("50000", true)]
    public async Task ValidationOnlyAcceptsNumbers(string input, bool expected)
    {
        var value = new Int32Value
        {
            InnerText = input
        };

        await Assert.That(value.IsValid).IsEqualTo(expected);
    }

    [Test]
    [Arguments("50%", 50000)]
    [Arguments("50000", 50000)]
    public async Task ReadsThresholdOfElement(string threshold, int expected)
    {
        var container = new Drawing.EffectContainer(
            $"<a:cont xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:biLevel thresh=\"{threshold}\" /></a:cont>");

        var level = container.GetFirstChild<Drawing.BiLevel>();

        await Assert.That(level).IsNotNull();
        await Assert.That(level.Threshold.Value).IsEqualTo(expected);
    }

    [Test]
    public async Task ReadsPercentagesOfStrictDocument()
    {
        using var stream = TestAssets.GetStream(TestAssets.TestFiles.Strict01);
        using var word = Packaging.WordprocessingDocument.Open(stream, false);
        var tints = word.MainDocumentPart.ThemePart.Theme.Descendants<Drawing.Tint>().ToList();

        await Assert.That(tints).IsNotEmpty();

        foreach (var tint in tints)
        {
            await Assert.That(tint.Val.InnerText).EndsWith("%");
            await Assert.That(tint.Val.HasValue).IsTrue();
            await Assert.That(tint.Val.Value).IsBetween(0, 100000);
        }
    }
}
