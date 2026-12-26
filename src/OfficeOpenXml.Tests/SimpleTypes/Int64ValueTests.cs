// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class Int64ValueTests : OpenXmlComparableSimpleValueTests<long>
{
    protected override OpenXmlComparableSimpleValue<long> Create(long input) => new Int64Value(input);

    protected override long[] Values => [long.MinValue, long.MinValue + 1, long.MaxValue - 1, long.MaxValue];

    public Int64ValueTests() : base(
        new Int64Value(10L),
        new Int64Value(10L),
        new Int64Value(20L))
    {
    }
}
