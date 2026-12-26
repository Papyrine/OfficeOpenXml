// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class TrueFalseBlankValueTests() : OpenXmlComparableSimpleValueTests<bool>(
    new TrueFalseBlankValue(false),
    new TrueFalseBlankValue(false),
    new TrueFalseBlankValue(true))
{
    protected override OpenXmlComparableSimpleValue<bool> Create(bool input) => new TrueFalseBlankValue(input);

    protected override bool[] Values => [true, false];
}
