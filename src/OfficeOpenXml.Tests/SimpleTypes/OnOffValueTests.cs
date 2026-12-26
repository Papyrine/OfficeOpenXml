// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class OnOffValueTests() : OpenXmlComparableSimpleValueTests<bool>(
    new OnOffValue(false),
    new OnOffValue(false),
    new OnOffValue(true))
{
    protected override OpenXmlComparableSimpleValue<bool> Create(bool input) => new OnOffValue(input);

    protected override bool[] Values => [true, false];
}
