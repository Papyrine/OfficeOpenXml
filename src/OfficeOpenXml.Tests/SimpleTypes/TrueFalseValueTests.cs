// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class TrueFalseValueTests : OpenXmlComparableSimpleValueTests<bool>
{
    protected override OpenXmlComparableSimpleValue<bool> Create(bool input) => new TrueFalseBlankValue(input);

    protected override bool[] Values => [true, false];

    public TrueFalseValueTests() : base(
        new TrueFalseValue(false),
        new TrueFalseValue(false),
        new TrueFalseValue(true))
    {
    }
}
