// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class HexBinaryValueTests : OpenXmlComparableSimpleReferenceTests<string>
{
    const string smallHexBinary = "12345678";
    const string largeHexBinary = "FEDCBA98";

    public HexBinaryValueTests()
    {
        SmallValue1 = new HexBinaryValue(smallHexBinary);
        SmallValue2 = new HexBinaryValue(smallHexBinary);

        NullValue1 = new HexBinaryValue();
        NullValue2 = new HexBinaryValue();

        LargeValue = new HexBinaryValue(largeHexBinary);
    }

    [Arguments(null, false)]
    [Arguments("", true)]
    [Arguments("a", false)]
    [Arguments("A", false)]
    [Arguments("zz", false)]
    [Arguments("gg", false)]
    [Arguments("bb", true)]
    [Arguments("0A", true)]
    [Arguments("5A", true)]
    [Arguments("5dA", false)]
    [Arguments("5AbC5AbC5AbC5AbC5AbC5AbC5AbC5AbC", true)]
    [Arguments("5AbC5AbC5AbC5AbC5AbC5AbC5AbC5Ab", false)]
    [Test]
    public async Task ValidateValue(string? innerText, bool expected)
    {
        var type = new HexBinaryValue
        {
            InnerText = innerText,
        };

        await Assert.That(type.IsValid).IsEqualTo(expected);
    }

    [Test]
    public async Task GetBytes()
    {
        var type = new HexBinaryValue();

        await Assert.That(type.TryGetBytes(out _)).IsFalse();

        type.InnerText = "00";
        await Assert.That(type.TryGetBytes(out var result1)).IsTrue();
        await Assert.That(result1).Count().IsEqualTo(1);
        await Assert.That((int) result1![0]).IsEqualTo(0);

        type.InnerText = "01";
        await Assert.That(type.TryGetBytes(out var result2)).IsTrue();
        await Assert.That(result2).Count().IsEqualTo(1);
        await Assert.That((int) result2![0]).IsEqualTo(1);

        type.InnerText = "FF";
        await Assert.That(type.TryGetBytes(out var result3)).IsTrue();
        await Assert.That(result3).Count().IsEqualTo(1);
        await Assert.That((int) result3![0]).IsEqualTo(0xFF);

        type.InnerText = "FFF";
        await Assert.That(type.TryGetBytes(out _)).IsFalse();

        type.InnerText = "FF01";
        await Assert.That(type.TryGetBytes(out var result4)).IsTrue();
        await Assert.That(result4).Count().IsEqualTo(2);
        await Assert.That((int) result4![0]).IsEqualTo(0xFF);
        await Assert.That((int) result4[1]).IsEqualTo(0x01);
    }

    [Test]
    [Arguments("zz")]
    [Arguments("00zz")]
    [Arguments(" A")]
    [Arguments("0x")]
    public async Task GetBytesOfInvalidValue(string value)
    {
        await Assert.That(new HexBinaryValue(value).TryGetBytes(out var bytes)).IsFalse();
        await Assert.That(bytes).IsNull();
    }

#if NET
    [Test]
    [Arguments("", 0, true)]
    [Arguments("FF01", 2, true)]
    [Arguments("ff01", 2, true)]
    [Arguments("FF01", 1, false)]
    [Arguments("FF01", 3, false)]
    [Arguments("zz", 1, false)]
    // Half of an odd length rounds down, so the buffer looks like the right size
    [Arguments("FFF", 1, false)]
    [Arguments(null, 0, false)]
    public async Task TryWriteBytes(string? value, int length, bool expected)
    {
        var buffer = new byte[length];

        await Assert.That(new HexBinaryValue(value).TryWriteBytes(buffer)).IsEqualTo(expected);

        if (expected)
        {
            await Assert.That(Convert.ToHexString(buffer)).IsEqualTo(value!.ToUpperInvariant());
        }
    }
#endif

    [Test]
    public async Task CreateFromBytes()
    {
        await Assert.That(HexBinaryValue.Create().Value).IsEqualTo(string.Empty);
        await Assert.That(HexBinaryValue.Create(0).Value).IsEqualTo("00");
        await Assert.That(HexBinaryValue.Create(1).Value).IsEqualTo("01");
        await Assert.That(HexBinaryValue.Create(0xFF).Value).IsEqualTo("FF");
        await Assert.That(HexBinaryValue.Create(0xFF, 0x01).Value).IsEqualTo("FF01");
        await Assert.That(HexBinaryValue.Create((byte[]) null!).Value).IsEqualTo(string.Empty);
    }

    // Upstream builds the text on the stack, which overflows for arrays of about 260 KB. If that comes back,
    // this doesn't fail like other tests: the stack overflow ends the whole test run.
    [Test]
    public async Task CreateFromManyBytes()
    {
        var bytes = new byte[400_000];

        for (var i = 0; i < bytes.Length; i++)
        {
            bytes[i] = (byte) i;
        }

        var value = HexBinaryValue.Create(bytes);
        var text = value.Value!;

        // Only the ends are compared, so that a failure doesn't print 800,000 characters
        await Assert.That(text.Length).IsEqualTo(800_000);
        await Assert.That(text.Substring(0, 8)).IsEqualTo("00010203");
        await Assert.That(text.Substring(text.Length - 8)).IsEqualTo("7C7D7E7F");
        await Assert.That(value.IsValid).IsTrue();
        await Assert.That(value.TryGetBytes(out var result)).IsTrue();
        await Assert.That(result.SequenceEqual(bytes)).IsTrue();

#if NET
        var fromSpan = HexBinaryValue.Create(new ReadOnlySpan<byte>(bytes));
        await Assert.That(string.Equals(fromSpan.Value, text, StringComparison.Ordinal)).IsTrue();

        var buffer = new byte[bytes.Length];
        await Assert.That(fromSpan.TryWriteBytes(buffer)).IsTrue();
        await Assert.That(buffer.SequenceEqual(bytes)).IsTrue();
#endif
    }
}
