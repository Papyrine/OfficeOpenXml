// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class ByteValueTests : OpenXmlComparableSimpleValueTests<byte>
{
    protected override OpenXmlComparableSimpleValue<byte> Create(byte input) => new ByteValue(input);

    protected override byte[] Values { get; } = [byte.MinValue, byte.MinValue + 1, byte.MaxValue - 1, byte.MaxValue];

    public ByteValueTests() : base(
        new ByteValue((byte)10),
        new ByteValue((byte)10),
        new ByteValue((byte)20))
    {
    }
}
