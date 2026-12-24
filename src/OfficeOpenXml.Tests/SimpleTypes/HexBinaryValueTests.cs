// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Tests.SimpleTypes
{
    [InheritsTests]
    public class HexBinaryValueTests : OpenXmlComparableSimpleReferenceTests<string>
    {
        private const string SmallHexBinary = "12345678";
        private const string LargeHexBinary = "FEDCBA98";

        public HexBinaryValueTests()
        {
            SmallValue1 = new HexBinaryValue(SmallHexBinary);
            SmallValue2 = new HexBinaryValue(SmallHexBinary);

            NullValue1 = new HexBinaryValue();
            NullValue2 = new HexBinaryValue();

            LargeValue = new HexBinaryValue(LargeHexBinary);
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
        public async Task ValidateValue(string innerText, bool expected)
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
            await Assert.That((int) result1[0]).IsEqualTo(0);

            type.InnerText = "01";
            await Assert.That(type.TryGetBytes(out var result2)).IsTrue();
            await Assert.That(result2).Count().IsEqualTo(1);
            await Assert.That((int) result2[0]).IsEqualTo(1);

            type.InnerText = "FF";
            await Assert.That(type.TryGetBytes(out var result3)).IsTrue();
            await Assert.That(result3).Count().IsEqualTo(1);
            await Assert.That((int) result3[0]).IsEqualTo(0xFF);

            type.InnerText = "FFF";
            await Assert.That(type.TryGetBytes(out _)).IsFalse();

            type.InnerText = "FF01";
            await Assert.That(type.TryGetBytes(out var result4)).IsTrue();
            await Assert.That(result4).Count().IsEqualTo(2);
            await Assert.That((int) result4[0]).IsEqualTo(0xFF);
            await Assert.That((int) result4[1]).IsEqualTo(0x01);
        }

        [Test]
        public async Task TryWriteBytesWithOddLengthReturnsFalse()
        {
            // InnerText has odd length (3 chars). Integer division means
            // InnerText.Length / 2 == 1, so a 1-byte buffer "matches" the
            // truncated size. The guard on line 142 uses && instead of ||,
            // so it falls through and the loop throws on the last Slice.
            HexBinaryValue type = new("FFF");
            var buffer = new byte[1]; // InnerText.Length / 2 with integer division

            await Assert.That(type.TryWriteBytes(buffer)).IsFalse();
        }

        [Test]
        public async Task CreateFromBytes()
        {
            await Assert.That(HexBinaryValue.Create().Value).IsEqualTo(string.Empty);
            await Assert.That(HexBinaryValue.Create(0).Value).IsEqualTo("00");
            await Assert.That(HexBinaryValue.Create(1).Value).IsEqualTo("01");
            await Assert.That(HexBinaryValue.Create(0xFF).Value).IsEqualTo("FF");
            await Assert.That(HexBinaryValue.Create(0xFF, 0x01).Value).IsEqualTo("FF01");
        }
    }
}
