// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class BooleanValueTests : OpenXmlComparableSimpleValueTests<bool>
{
    protected override OpenXmlComparableSimpleValue<bool> Create(bool input) => new BooleanValue(input);

    protected override bool[] Values => [true, false];

    public BooleanValueTests() : base(
        new BooleanValue(false),
        new BooleanValue(false),
        new BooleanValue(true))
    {
    }
}
