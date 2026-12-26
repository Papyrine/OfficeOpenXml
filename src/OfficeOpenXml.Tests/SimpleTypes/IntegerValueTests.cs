// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class IntegerValueTests : OpenXmlComparableSimpleValueTests<long>
{
    protected override OpenXmlComparableSimpleValue<long> Create(long input) => new IntegerValue(input);

    protected override long[] Values => [long.MinValue, long.MinValue + 1, 0, long.MaxValue - 1, long.MaxValue];

    public IntegerValueTests() : base(
        new IntegerValue(10L),
        new IntegerValue(10L),
        new IntegerValue(20L))
    {
    }
}
